VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCobDocRel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Documentos em Cobrança"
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
   Icon            =   "FrmCobDocRel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   60
      TabIndex        =   0
      Top             =   60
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
      Begin VB.CheckBox ChkEfetivado 
         Caption         =   "Marcar como Efetivado"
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
         Height          =   345
         Left            =   600
         TabIndex        =   39
         Top             =   3000
         Width           =   1485
      End
      Begin VB.TextBox TxtEspecieFinal 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4290
         MaxLength       =   2
         TabIndex        =   35
         Top             =   2970
         Width           =   600
      End
      Begin VB.TextBox TxtEspecieInicial 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3420
         MaxLength       =   2
         TabIndex        =   34
         Top             =   2970
         Width           =   600
      End
      Begin VB.CommandButton CmdEfetivar 
         Height          =   500
         Left            =   1890
         Picture         =   "FrmCobDocRel.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Efetivar"
         Top             =   5800
         Width           =   1750
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   5145
         Left            =   6570
         TabIndex        =   1
         Top             =   330
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
         _ExtentY        =   9075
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
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4470
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   3
            Top             =   435
            Width           =   1900
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4470
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   435
            Width           =   1900
         End
         Begin VB.CommandButton CmdTodos 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2030
            Picture         =   "FrmCobDocRel.frx":0BD4
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   2505
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhun 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2030
            Picture         =   "FrmCobDocRel.frx":0D9E
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   2895
            Width           =   350
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   2
            Top             =   180
            Width           =   1900
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2400
            TabIndex        =   4
            Top             =   180
            Width           =   1900
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   500
         Left            =   3660
         Picture         =   "FrmCobDocRel.frx":0F68
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Cancelar"
         Top             =   5800
         Width           =   1750
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   500
         Left            =   120
         Picture         =   "FrmCobDocRel.frx":1272
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "OK"
         Top             =   5800
         Width           =   1750
      End
      Begin Threed.SSFrame FraCod 
         Height          =   2055
         Left            =   570
         TabIndex        =   8
         Top             =   3360
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   3625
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
         Begin VB.TextBox TxtEmiFn 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2950
            MaxLength       =   10
            TabIndex        =   20
            Top             =   900
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiIn 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   10
            TabIndex        =   18
            Top             =   900
            Width           =   1400
         End
         Begin VB.TextBox TxtLoteInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   2
            TabIndex        =   10
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtLoteFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2950
            MaxLength       =   2
            TabIndex        =   12
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtCobradorInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   2
            TabIndex        =   22
            Top             =   1250
            Width           =   1400
         End
         Begin VB.TextBox TxtCobradorFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2950
            MaxLength       =   2
            TabIndex        =   24
            Top             =   1250
            Width           =   1400
         End
         Begin VB.TextBox TxtVencimentoInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   10
            TabIndex        =   26
            Top             =   1600
            Width           =   1400
         End
         Begin VB.TextBox TxtVencimentoFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2950
            MaxLength       =   10
            TabIndex        =   28
            Top             =   1600
            Width           =   1400
         End
         Begin VB.TextBox TxtCheckOutFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2950
            MaxLength       =   2
            TabIndex        =   16
            Top             =   550
            Width           =   1400
         End
         Begin VB.TextBox TxtCheckOutInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   2
            TabIndex        =   14
            Top             =   550
            Width           =   1400
         End
         Begin VB.Label LblAte 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2760
            TabIndex        =   19
            Top             =   900
            Width           =   105
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "&Entrada:"
            Height          =   210
            Left            =   80
            TabIndex        =   17
            Top             =   900
            Width           =   600
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "Lote :"
            Height          =   195
            Left            =   80
            TabIndex        =   9
            Top             =   200
            Width           =   405
         End
         Begin VB.Label LblLoteA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2760
            TabIndex        =   11
            Top             =   200
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Local Cobrança:"
            Height          =   195
            Index           =   0
            Left            =   80
            TabIndex        =   21
            Top             =   1250
            Width           =   1170
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2760
            TabIndex        =   23
            Top             =   1250
            Width           =   105
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Vencimento:"
            Height          =   195
            Left            =   80
            TabIndex        =   25
            Top             =   1600
            Width           =   885
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2760
            TabIndex        =   27
            Top             =   1600
            Width           =   105
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2760
            TabIndex        =   15
            Top             =   550
            Width           =   105
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Checkout :"
            Height          =   195
            Left            =   80
            TabIndex        =   13
            Top             =   550
            Width           =   780
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5730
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2580
         Left            =   600
         TabIndex        =   32
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   240
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4551
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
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
            Height          =   2040
            Left            =   200
            Sorted          =   -1  'True
            TabIndex        =   33
            Top             =   390
            Width           =   4035
         End
      End
      Begin VB.Label LblDisp 
         Alignment       =   2  'Center
         BackColor       =   &H00E3FDFB&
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
         Height          =   285
         Left            =   5790
         TabIndex        =   38
         Top             =   5820
         Width           =   5325
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   195
         Left            =   4080
         TabIndex        =   37
         Top             =   3015
         Width           =   105
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Espécie:"
         Height          =   195
         Index           =   1
         Left            =   2700
         TabIndex        =   36
         Top             =   3000
         Width           =   615
      End
   End
End
Attribute VB_Name = "FrmCobDocRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim RedutorIni As String
Dim RedutorFim As String
Dim DataOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    Ativa_Botao
    CmdEfetivar.Enabled = False
    CarregaEmpresa
    TxtEspecieInicial = "CH": TxtEspecieFinal = "CH"
    TxtLoteInicial = "00": TxtLoteFinal = "99"
    TxtCheckOutInicial = "00": TxtCheckOutFinal = "99"
    TxtVencimentoInicial = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtVencimentoFinal = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtCobradorInicial = "00": TxtCobradorFinal = "99"
    '****************************************************************************************************************************
    SQL = "SELECT Min(Nome) FROM CadCliente"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    TxtNomeInicial = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Nome) FROM CadCliente"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    TxtNomeFinal = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtEmiIn = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtEmiFn = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    '****************************************************************************************************************************
    DataOk = False
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ChkEfetivado.Value = 0
    '****************************************************************************************************************************
    If EmpresaFixa = "00" Then
       ChkEfetivado.Enabled = True
    Else
       ChkEfetivado.Enabled = False
    End If
End Sub
'*********************************************************************************************************************************
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Print #1, "Cheques a Vista                         CobChVista.rpt"
        Print #1, "Cheques Pré Datados                     CobChPre.rpt"
        Print #1, "Cheques Pré Datados Docs.Dvs.Emitidos   CobDoc.rpt"
        Print #1, "Cheques a Efetivar na Matriz            CobDocMatriz.rpt"
        Print #1, "Cheques NÃO Efetivados na Matriz        CobDocNaoMatriz.rpt"
        Print #1, "Cheques por Vencimentos                 CobDocCHVenc.rpt"
        Print #1, "Cheques Previsão Recebimento            CobDocPrevisao.rpt"
        Print #1, "Cheques Previsão Rec.Sintético          CobDocPrevisaoS.rpt"
        Print #1, "Cheques GTV                             CobDocChGtv.rpt"
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <='45' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdTodos_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhun_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    QtdBotao = "07"
    SQL = "SELECT * FROM MnuBotao WHERE Programa = " + MSqlStr(UCase("CobDocRel"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + QtdBotao + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa = " + MSqlStr(UCase("CobDocRel"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CobDocRel ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CobDocRel"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Chs.Vista"
        Botao(2) = "Chs.Prazo"
        Botao(3) = "Docs.Dvs"
        Botao(4) = "Efetivação Matriz"
        Botao(5) = "NÃO Efetivados"
        Botao(6) = "Chs.Vencimento"
        Botao(7) = "Chs.Diversos"
        For A = 1 To QtdBotao
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("CobDocRel")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + AspTip + MascRet + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(QtdBotao, "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CobDocRel"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("CobDocRel")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + UsuarioOracle + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
End Sub
Private Sub TxtLoteInicial_GotFocus()
    TxtLoteInicial.SelStart = 0
    TxtLoteInicial.SelLength = Len(TxtLoteInicial)
    TxtLoteInicial.BackColor = &H80000016
End Sub
Private Sub TxtLoteInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoteInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoteInicial_LostFocus()
    TxtLoteInicial.BackColor = &H80000005
    If Len(TxtLoteInicial) <> 0 Then
        MascTip = "##": MascCpo = TxtLoteInicial: Mascara: TxtLoteInicial = MascRet
    End If
End Sub
Private Sub TxtLoteFinal_GotFocus()
    TxtLoteFinal.SelStart = 0
    TxtLoteFinal.SelLength = Len(TxtLoteFinal)
    TxtLoteFinal.BackColor = &H80000016
End Sub
Private Sub TxtLoteFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoteFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoteFinal_LostFocus()
    TxtLoteFinal.BackColor = &H80000005
    If Len(TxtLoteFinal) <> 0 Then
        MascTip = "##": MascCpo = TxtLoteFinal: Mascara: TxtLoteFinal = MascRet
    End If
End Sub
Private Sub TxtCheckoutInicial_GotFocus()
    TxtCheckOutInicial.SelStart = 0
    TxtCheckOutInicial.SelLength = Len(TxtCheckOutInicial)
    TxtCheckOutInicial.BackColor = &H80000016
End Sub
Private Sub TxtCheckoutInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCheckoutInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCheckoutInicial_LostFocus()
    TxtCheckOutInicial.BackColor = &H80000005
    If Len(TxtCheckOutInicial) <> 0 Then
        MascTip = "##": MascCpo = TxtCheckOutInicial: Mascara: TxtCheckOutInicial = MascRet
    End If
End Sub
Private Sub TxtCheckoutFinal_GotFocus()
    TxtCheckOutFinal.SelStart = 0
    TxtCheckOutFinal.SelLength = Len(TxtCheckOutFinal)
    TxtCheckOutFinal.BackColor = &H80000016
End Sub
Private Sub TxtCheckoutFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCheckoutFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCheckoutFinal_LostFocus()
    TxtCheckOutFinal.BackColor = &H80000005
    If Len(TxtCheckOutFinal) <> 0 Then
        MascTip = "##": MascCpo = TxtCheckOutFinal: Mascara: TxtCheckOutFinal = MascRet
    End If
End Sub
Private Sub TxtVencimentoInicial_GotFocus()
    If Val(TxtVencimentoInicial) = 0 Then
        TxtVencimentoInicial = Format(Date, "DD/MM/YYYY")
    End If
    TxtVencimentoInicial.SelStart = 0
    TxtVencimentoInicial.SelLength = Len(TxtVencimentoInicial)
End Sub
Private Sub TxtVencimentoInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimentoInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtVencimentoInicial_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtVencimentoInicial: Mascara: TxtVencimentoInicial = MascRet
End Sub
Private Sub TxtVencimentoFinal_GotFocus()
    If Val(TxtVencimentoFinal) = 0 Then
        TxtVencimentoFinal = Format(Date, "DD/MM/YYYY")
    End If
    TxtVencimentoFinal.SelStart = 0
    TxtVencimentoFinal.SelLength = Len(TxtVencimentoFinal)
End Sub
Private Sub TxtVencimentoFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimentoFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtVencimentoFinal_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtVencimentoFinal: Mascara: TxtVencimentoFinal = MascRet
End Sub
Private Sub TxtCobradorInicial_GotFocus()
    TxtCobradorInicial.SelStart = 0
    TxtCobradorInicial.SelLength = Len(TxtCobradorInicial)
    TxtCobradorInicial.BackColor = &H80000016
End Sub
Private Sub TxtCobradorInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobradorInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCobradorInicial_LostFocus()
    TxtCobradorInicial.BackColor = &H80000005
    If Len(TxtCobradorInicial) <> 0 Then
        MascTip = "##": MascCpo = TxtCobradorInicial: Mascara: TxtCobradorInicial = MascRet
    End If
End Sub
Private Sub TxtCobradorFinal_GotFocus()
    TxtCobradorFinal.SelStart = 0
    TxtCobradorFinal.SelLength = Len(TxtCobradorFinal)
    TxtCobradorFinal.BackColor = &H80000016
End Sub
Private Sub TxtCobradorFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobradorFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCobradorFinal_LostFocus()
    TxtCobradorFinal.BackColor = &H80000005
    If Len(TxtCobradorFinal) <> 0 Then
        MascTip = "##": MascCpo = TxtCobradorFinal: Mascara: TxtCobradorFinal = MascRet
    End If
End Sub
Private Sub TxtEspecieInicial_GotFocus()
    TxtEspecieInicial.SelStart = 0
    TxtEspecieInicial.SelLength = Len(TxtEspecieInicial)
    TxtEspecieInicial.BackColor = &H80000016
End Sub
Private Sub TxtEspecieInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecieInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEspecieInicial_LostFocus()
    TxtEspecieInicial.BackColor = &H80000005
End Sub
Private Sub TxtEspecieFinal_GotFocus()
    TxtEspecieFinal.SelStart = 0
    TxtEspecieFinal.SelLength = Len(TxtEspecieFinal)
    TxtEspecieFinal.BackColor = &H80000016
End Sub
Private Sub TxtEspecieFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecieFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEspecieFinal_LostFocus()
    TxtEspecieFinal.BackColor = &H80000005
End Sub
Private Sub TxtNomeInicial_GotFocus()
    TxtNomeInicial.SelStart = 0
    TxtNomeInicial.SelLength = Len(TxtNomeInicial)
    TxtNomeInicial.BackColor = &H80000016
End Sub
Private Sub TxtNomeInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNomeInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNomeInicial_LostFocus()
    TxtNomeInicial.BackColor = &H80000005
End Sub
Private Sub TxtNomeFinal_GotFocus()
    TxtNomeFinal.SelStart = 0
    TxtNomeFinal.SelLength = Len(TxtNomeFinal)
    TxtNomeFinal.BackColor = &H80000016
End Sub
Private Sub TxtNomeFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNomeFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNomeFinal_LostFocus()
    TxtNomeFinal.BackColor = &H80000005
    If TxtNomeFinal < TxtNomeInicial Then TxtNomeFinal = TxtNomeFinal + "ZZZ"
End Sub
Private Sub TxtEmiIn_GotFocus()
    If Val(TxtEmiIn) = 0 Then
        TxtEmiIn = TxtEmissaoInicial
    End If
    TxtEmiIn.SelStart = 0
    TxtEmiIn.SelLength = Len(TxtEmiIn)
End Sub
Private Sub TxtEmiIn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiIn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiIn_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiIn: Mascara: TxtEmiIn = MascRet
End Sub
Private Sub TxtEmiFn_GotFocus()
    If Val(TxtEmiFn) = 0 Then
        TxtEmiFn = TxtEmissaoFinal
    End If
    TxtEmiFn.SelStart = 0
    TxtEmiFn.SelLength = Len(TxtEmiFn)
End Sub
Private Sub TxtEmiFn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiFn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiFn_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiFn: Mascara: TxtEmiFn = MascRet
    If DataOk = False Then
    End If
    DataOk = True
End Sub
Private Sub CmdImpOK_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
     If ListaRelatorio.ListIndex < 0 Then
       MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
       ListaRelatorio.SetFocus
       Exit Sub
    End If
 
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CobDocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CobDocRel  AS "
    SQL = SQL + " SELECT * FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Registro IN (" + Chr(13)
    SQL = SQL + "            SELECT Registro FROM CobDoc" + Chr(13)
    SQL = SQL + "            WHERE  Vencimento  BETWEEN " + MSqlDat(TxtVencimentoInicial) + " AND " + MSqlDat(TxtVencimentoFinal) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Lote BETWEEN " + MSqlStr(TxtLoteInicial) + " AND " + MSqlStr(TxtLoteFinal) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Checkout BETWEEN " + MSqlStr(TxtCheckOutInicial) + " AND " + MSqlStr(TxtCheckOutFinal) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Cobrador BETWEEN " + MSqlStr(TxtCobradorInicial) + " AND " + MSqlStr(TxtCobradorFinal) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Especie BETWEEN " + MSqlStr(TxtEspecieInicial) + " AND " + MSqlStr(TxtEspecieFinal) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Pagamento IS NULL" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            AND Entrada  BETWEEN " + MSqlDat(TxtEmiIn) + " AND " + MSqlDat(TxtEmiFn) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "            " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Loja") + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "           )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ChkEfetivado.Value = 1 Then
        CmdEfetivar.Enabled = True
    End If
    '****************************************************************************************************************************
End Sub
Private Sub CmdEfetivar_Click()
    CmdEfetivar.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Efetivando Matriz"
    '****************************************************************************************************************************
    SQL = " UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Efetivado = " + MSqlStr("X")
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + UsuarioOracle + ".CobDocRel)"
    SQL = SQL + " AND CobDoc.Efetivado IS NULL "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    TxtLoteInicial = ""
    TxtLoteFinal = ""
    TxtVencimentoInicial = ""
    TxtVencimentoFinal = ""
    TxtCheckOutInicial = ""
    TxtCheckOutFinal = ""
    TxtCobradorInicial = ""
    TxtCobradorFinal = ""
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
