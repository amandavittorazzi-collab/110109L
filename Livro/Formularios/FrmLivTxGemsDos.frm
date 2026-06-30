VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivTxGemsDos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exportação  das Gems "
   ClientHeight    =   3630
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4800
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   6.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivTxGemsDos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3761.658
   ScaleMode       =   0  'User
   ScaleWidth      =   4800
   Begin Threed.SSFrame FrmImprimir 
      Height          =   3720
      Left            =   90
      TabIndex        =   0
      Top             =   -150
      Width           =   4605
      _Version        =   65536
      _ExtentX        =   8123
      _ExtentY        =   6562
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   3030
         TabIndex        =   14
         Top             =   2670
         Width           =   1200
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   330
         TabIndex        =   13
         Top             =   2700
         Width           =   1200
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   2325
         Left            =   180
         TabIndex        =   1
         Top             =   210
         Width           =   4245
         _Version        =   65536
         _ExtentX        =   7488
         _ExtentY        =   4101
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
         Alignment       =   2
         Begin VB.TextBox TxtLivro 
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
            Left            =   3000
            MaxLength       =   2
            TabIndex        =   4
            Top             =   1300
            Width           =   435
         End
         Begin VB.TextBox TxtDataFin 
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
            Left            =   2600
            MaxLength       =   10
            TabIndex        =   12
            Top             =   1900
            Width           =   1200
         End
         Begin VB.TextBox TxtRegistroFin 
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
            Left            =   2700
            MaxLength       =   8
            TabIndex        =   8
            Top             =   1600
            Width           =   1000
         End
         Begin VB.TextBox TxtRegistroIni 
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
            Left            =   1100
            MaxLength       =   8
            TabIndex        =   6
            Top             =   1600
            Width           =   1000
         End
         Begin VB.TextBox TxtDataIni 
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
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   10
            Top             =   1900
            Width           =   1200
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa do Livro Fiscal :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   3
            Top             =   1305
            Width           =   1770
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   165
            Left            =   2300
            TabIndex        =   11
            Top             =   1900
            Width           =   105
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   165
            Left            =   2300
            TabIndex        =   7
            Top             =   1600
            Width           =   105
         End
         Begin VB.Label LblRegistro 
            AutoSize        =   -1  'True
            Caption         =   "&Registro :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   5
            Top             =   1600
            Width           =   675
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   1900
            Width           =   435
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Este Módulo Exporta para o Sistema Integrado  os Valores  para serem carregados das GEMS para o Sistema Livro Fiscal DOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   675
            Left            =   150
            TabIndex        =   2
            Top             =   300
            Width           =   3915
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2100
         Top             =   2640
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
   End
End
Attribute VB_Name = "FrmLivTxGemsDos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Empresa As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    Me.Height = 4000
    Me.Width = 4800
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtDataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: DataIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
          If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
          MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: TxtDataFin = MascRet
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRetSql
    '*********************************************************
    On Error Resume Next
    '*********************************************************
    SQL = "SELECT Min(Registro) FROM  EstGems "
    SQL = SQL + " WHERE LPAD(Registro, 2 ) = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + DataIni + " AND " + DataFin
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtRegistroIni = TblCons(0)
    '*********************************************************
    SQL = "SELECT Max(Registro) FROM  EstGems "
    SQL = SQL + " WHERE LPAD(Registro, 2 ) = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + DataIni + " AND " + DataFin
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtRegistroFin = TblCons(0)
    '*********************************************************
    TxtLivro.SetFocus
    '*********************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    Open "C:\Linner\WorkLiv" For Output As #1
    Print #1, TxtLivro
    Print #1, Format(TblWorkEmp("Data"), "DDMMYY")
    Close #1
    MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: DataIni = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: DataFin = MascRetSql
    Screen.MousePointer = vbHourglass
    '*********************************************************
    SQL = "SELECT Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    SQLExecutar SQL
    Set TblCons = Comando.Execute
        SQL = "SELECT Uf FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        SQLExecutar SQL
        Set TblConsCep = Comando.Execute
        UfEmpresa = TblConsCep("UF")
        Set TblConsCep = Nothing
    Set TblCons = Nothing
    '*********************************************************
    SQL = "SELECT Parametro FROM  LivParametro"
    SQL = SQL + " WHERE "
    SQL = SQL + " Codigo = " + MSqlStr("0001")
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    CodAdSt = Trim(TblCons("Parametro"))
    Set TblCons = Nothing
    '*********************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " EstGemsItem.Registro As Registro," + Chr(13)
    SQL = SQL + " CadProduto.TipoEntVista As TipoVista ,CadProduto.TipoEntPrazo As TipoPrazo ," + Chr(13)
    SQL = SQL + " CadProduto.TipoEntVistaOu As TipoVistaOu ,CadProduto.TipoEntPrazoOu As TipoPrazoOu," + Chr(13)
    SQL = SQL + " LivSTributaria.Tipo As Tipo," + Chr(13)
    SQL = SQL + " EstGemsItem.Icms As Aliquota," + Chr(13)
    SQL = SQL + " SUM(EstGemsItem.Quantidade * EstGemsItem.BaseIcms) As BaseIcms," + Chr(13)
    SQL = SQL + " SUM(EstGemsItem.Total) As Contabil" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " EstGems," + Chr(13)
    SQL = SQL + " EstGemsItem," + Chr(13)
    SQL = SQL + " CadProduto," + Chr(13)
    SQL = SQL + " LivSTributaria" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " EstGems.Registro = EstGemsItem.Registro" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " EstGemsItem.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " CadProduto.Situacao = LivSTributaria.Codigo" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " LPAD(EstGems.Registro,2 ) = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " EstGems.Registro BETWEEN " + MSqlStr(TxtRegistroIni) + " AND " + MSqlStr(TxtRegistroFin) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " EstGems.Data BETWEEN " + DataIni + " AND " + DataFin + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " EstGemsItem.Registro," + Chr(13)
    SQL = SQL + " CadProduto.TipoEntVista,CadProduto.TipoEntPrazo," + Chr(13)
    SQL = SQL + " CadProduto.TipoEntVistaOu,CadProduto.TipoEntPrazoOu," + Chr(13)
    SQL = SQL + " LivSTributaria.TIPO," + Chr(13)
    SQL = SQL + " EstGemsItem.Icms"
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Arq = "F:\Varejo\CADLIV" + TxtLivro + ".TXT"
        Open Arq For Output As #1
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Ac <> TblCons("Registro") Then
                SQL = " SELECT * FROM EstGems "
                SQL = SQL + " WHERE"
                SQL = SQL + " Registro = " + MSqlStr(TblCons("Registro"))
                SQLExecutar SQL
                Set TblConsGems = Comando.Execute
                IcmsSt = TblConsGems("IcmsSt")
                '*********************************************************
                SQL = "SELECT Cep FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblConsGems("DocumentoEmitente"))
                SQLExecutar SQL
                Set TblConsFor = Comando.Execute
                    SQL = "SELECT Uf FROM Cep WHERE Codigo = " + MSqlStr(TblConsFor("Cep"))
                    SQLExecutar SQL
                    Set TblConsCep = Comando.Execute
                    UfFornecedor = TblConsCep("UF")
                    Set TblConsCep = Nothing
                Set TblConsFor = Nothing
                '*********************************************************
                Ac = TblCons("Registro")
            End If
            Aliquota = TblCons("Aliquota")
            Contabil = TblCons("Contabil")
            BaseIcms = TblCons("BaseIcms")
            BaseIpi = 0
            Isenta = 0
            Outras = 0
            If TblCons("Tipo") = "IS" Then Isenta = TblCons("Contabil"): BaseIcms = 0
            If TblCons("Tipo") = "OU" Then Outras = TblCons("Contabil"): BaseIcms = 0
            If TblCons("Tipo") = "ST" Then Outras = TblCons("Contabil"): BaseIcms = 0
            Print #1, Right(TblConsGems("Registro"), 4); "*";
            Print #1, Left(TblConsGems("DocumentoEmitente"), 5); "*";
            Print #1, Right("000000" + TblConsGems("Documento"), 6); "*";
            Print #1, Left(TblConsGems("DocumentoSerie") + "  ", 2); "*";
            If UfEmpresa = UfFornecedor Then
                If Val(Replace(TblConsGems("Prazo"), "/", "")) = 0 Then
                    TipoMovimento = TblCons("TipoVista")
                Else
                    TipoMovimento = TblCons("TipoPrazo")
                End If
            Else
                If Val(TblConsGems("Prazo")) = 0 Then
                    TipoMovimento = TblCons("TipoVistaOu")
                Else
                    TipoMovimento = TblCons("TipoPrazoOu")
                End If
           End If
            Print #1, TipoMovimento; "*";
            Print #1, Right("0000000000" + Mid(Str(Int(Contabil * 100)), 2, 10), 10); "*";
            Print #1, Right("0000000000" + Mid(Str(Int(BaseIcms * 100)), 2, 10), 10); "*";
            Print #1, Right("0000" + Mid(Str(Int(Aliquota * 100)), 2, 4), 4); "*";
            Print #1, Right("0000000000" + Mid(Str(Int(Isenta * 100)), 2, 10), 10); "*";
            Print #1, Right("0000000000" + Mid(Str(Int(Outras * 100)), 2, 10), 10); "*";
            Print #1, Right("0000000000" + Mid(Str(Int(BaseIpi * 100)), 2, 10), 10); "*";
            If IcmsSt > 0 Then
                Print #1, CodAdSt; "*";
                Print #1, Right("0000000000" + Mid(Str(Int(IcmsSt * 100)), 2, 10), 10); "*";
            Else
                Print #1, "00"; "*";
                Print #1, "0000000000"; "*";
            End If
            Print #1, Format(TblConsGems("DocumentoData"), "DDMMYY"); "*";
            Print #1, TblConsGems("Cfop"); "*";
            Print #1, UfFornecedor; "*";
            Print #1, Format(TblConsGems("DocumentoData"), "DDMMYY"); "*";
            Print #1, Right(TblConsGems("Registro"), 6)
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        Set TblConsGems = Nothing
        Close #1
        Me.Hide
        MsgBox ("Gerado arquivo com sucesso !!!")
        If ArquivExiste("C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe") Then
            Editor = "C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe"
        End If
        If ArquivExiste("C:\Arquivos de programas\WindowsNT\Acessórios\Wordpad.exe") Then
            Editor = "C:\Arquivos de programas\WindowsNT\Acessórios\Wordpad.exe"
        End If
        If ArquivExiste("C:\Program Files\Accessories\Wordpad.exe") Then
            Editor = "C:\Program Files\Accessories\Wordpad.exe"
        End If
        If ArquivExiste("C:\Arquivos de programas\Acessórios\Wordpad.exe") Then
            Editor = "C:\Arquivos de programas\Acessórios\Wordpad.exe"
        End If
        If ArquivExiste("C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe") Then
            Editor = "C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe"
        End If
        'RetVal = Shell(Editor + " " + Arq, vbMaximizedFocus)
    End If
    Screen.MousePointer = 0
    RetVal = Shell("F:\Integrado\" + CaminhoOracle + "\Livro\GerLivOr.Bat ", vbNormalFocus)
    Unload Me
End Sub
Private Sub TxtLivro_GotFocus()
    If TxtLivro = "" Then TxtLivro = TblWorkEmp("Empresa")
    TxtLivro.SelStart = 0
    TxtLivro.SelLength = Len(TxtLivro)
    TxtLivro.BackColor = &H80000016
End Sub
Private Sub TxtLivro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivro_LostFocus()
    TxtLivro.BackColor = &H80000005
    MascTip = "##": MascCpo = TxtLivro: Mascara: TxtLivro = MascRet
End Sub
Private Sub TxtRegistroIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegistroIni.SelStart = 0
    TxtRegistroIni.SelLength = Len(TxtRegistroIni)
    TxtRegistroIni.BackColor = &H80000016
End Sub
Private Sub TxtRegistroIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroIni = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroIni
        FrmGridEstGems.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistroIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistroIni_LostFocus()
    TxtRegistroIni.BackColor = &H80000005
    MascTip = "########": MascCpo = TxtRegistroIni: Mascara: TxtRegistroIni = TblWorkEmp("Empresa") + Mid(MascRet, 3)
End Sub
Private Sub TxtRegistroFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegistroFin.SelStart = 0
    TxtRegistroFin.SelLength = Len(TxtRegistroFin)
    TxtRegistroFin.BackColor = &H80000016
End Sub
Private Sub TxtRegistroFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroFin = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroFin
        FrmGridEstGems.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistroFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistroFin_LostFocus()
    TxtRegistroFin.BackColor = &H80000005
    MascTip = "########": MascCpo = TxtRegistroFin: Mascara: TxtRegistroFin = TblWorkEmp("Empresa") + Mid(MascRet, 3)
End Sub
Private Sub TxtDataIni_GotFocus()
    If TxtDataIni = "" Or Val(TxtDataIni) = 0 Then
        TxtDataIni = CStr(TblWorkEmp("Data"))
    End If
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
    TxtDataIni.BackColor = &H80000016
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataIni_LostFocus()
    TxtDataIni.BackColor = &H80000005
    If Len(TxtDataIni) <> 0 Then
        Set Foco = Me.TxtDataIni
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    If TxtDataFin = "" Or Val(TxtDataFin) = 0 Then
        TxtDataFin = CStr(TblWorkEmp("Data"))
    End If
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
    TxtDataFin.BackColor = &H80000016
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataFin_LostFocus()
    TxtDataFin.BackColor = &H80000005
    If Len(TxtDataFin) <> 0 Then
        Set Foco = Me.TxtDataFin
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
    End If
End Sub
    
    
