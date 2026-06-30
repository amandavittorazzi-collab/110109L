VERSION 5.00
Begin VB.Form FrmSicSocWebTx 
   Caption         =   "Exportação das Cotações WEB"
   ClientHeight    =   6480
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
   Icon            =   "FrmSicSocWebTx.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6480
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin VB.ListBox ListaCotacao 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3765
         Left            =   4000
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   5
         Top             =   700
         Width           =   3300
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   3700
         TabIndex        =   2
         Top             =   4700
         Width           =   6120
      End
      Begin VB.CommandButton CmdCancel 
         Height          =   900
         Left            =   5820
         Picture         =   "FrmSicSocWebTx.frx":058A
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5400
         Width           =   5500
      End
      Begin VB.CommandButton CmdOK 
         Height          =   900
         Left            =   120
         Picture         =   "FrmSicSocWebTx.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5400
         Width           =   5500
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "   EE  COTAÇÃO     DATA"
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
         Height          =   195
         Left            =   4000
         TabIndex        =   6
         Top             =   500
         Width           =   3300
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4005
         Left            =   7600
         Picture         =   "FrmSicSocWebTx.frx":0B9E
         Stretch         =   -1  'True
         Top             =   500
         Width           =   3495
      End
      Begin VB.Image Image3 
         Height          =   645
         Left            =   400
         Picture         =   "FrmSicSocWebTx.frx":6E44
         Stretch         =   -1  'True
         Top             =   3840
         Width           =   645
      End
      Begin VB.Label LblArquivo 
         AutoSize        =   -1  'True
         Caption         =   "&Arquivo WEB :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2000
         TabIndex        =   1
         Top             =   4700
         Width           =   1260
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   4005
         Left            =   300
         Picture         =   "FrmSicSocWebTx.frx":BB3A
         Stretch         =   -1  'True
         Top             =   500
         Width           =   3495
      End
   End
End
Attribute VB_Name = "FrmSicSocWebTx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtArquivo = "F:\INTEGRADO\COTACAOWEB\BASECOTACAO.MDB"
    CarregaLista
End Sub
Private Sub CarregaLista()
        ListaCotacao.Clear
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " R.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " R.Registro AS Registro," + Chr(13)
        SQL = SQL + " R.Data AS Data" + Chr(13)
        SQL = SQL + " FROM SicSocRes R" + Chr(13)
        SQL = SQL + " WHERE R.WebRx IS NULL" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               Ms = TblCons("Empresa") + " "
               Ms = Ms + TblCons("Registro") + " "
               Ms = Ms + Format(TblCons("Data"), "DD/MM/YYYY")
               ListaCotacao.AddItem (Ms)
               TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaCotacao.ListCount - 1
            ListaCotacao.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaCotacao.ListCount - 1
            ListaCotacao.Selected(A) = True
        Next A
    End If
    ListaCotacao.TopIndex = 0
    ListaCotacao.ListIndex = -1
End Sub
Private Sub CmdOk_Click()
    If PLstCount(ListaCotacao) = 0 Then
        MsgBox "Selecione pelo menos um Registro", vbExclamation, "Atenção !!!"
        ListaCotacao.SetFocus
        Exit Sub
    End If
    '***********************************************
    If Not (ArquivExiste("C:\LINNER\WEB.SYS")) Then
       PastaWeb = UCase(InputBox("INFORME A PASTA PARA COTAÇAO (PPP)", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
       PastaWeb = PFormat(PastaWeb, "###")
       Open "C:\LINNER\WEB.SYS" For Output As #1
       Print #1, PastaWeb
       Close #1
    Else
        Open "C:\LINNER\WEB.SYS" For Input As #1
        Line Input #1, WW
        PastaWeb = WW
        Close #1
    End If
    '***********************************************
    Open "C:\LINNER\WEB.INI" For Output As #1
    Print #1, ";SOBE COTAÇÃO WEB PARA O SERVIDOR FTP."
    Print #1, "OPEN 201.16.217.193"
    Print #1, "USER"
    Print #1, "superus"
    Print #1, "j8lk9cnd"
    Print #1, "CD DADOS"
    Print #1, "CD COTACAO"
    Print #1, "CD CLIENTES"
    Print #1, "CD " + PastaWeb
    Print #1, "PUT F:\INTEGRADO\COTACAOWEB\BASECOTACAO.MDB"
    Print #1, "CLOSE"
    Print #1, "BYE"
    Close #1
    '***********************************************
    SQL = " SELECT COUNT(*) FROM SicSocRes WHERE WebTx IS NULL"
    SQL = SQL + PLstSel("A", ListaCotacao, 13, "L", False, "Empresa||' '||Registro")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Reg = TblCons(0)
    Set TblCons = Nothing
    If Reg = 0 Then
        Me.Hide
        FrmSicSocRes.Hide
        MsgBox "Não Existem Registro para serem exportados para WEB", vbExclamation, "Atenção !!!"
        FrmSicSocRes.Show
        Me.Show: DoEvents
        GoTo 1000
    End If
    '***********************************************
    Me.Hide
    FrmSicSocRes.Hide
    Msg = MsgBox("Deseja Exportar agora todas as Solicitações para a WEB ???", vbExclamation + vbYesNo, "Atenção!")
    FrmSicSocRes.Show
    Me.Show: DoEvents
    If Msg = vbYes Then
        '***********************************************
        Screen.MousePointer = vbHourglass
        '***********************************************
        '**************** ARQUIVO MDB ******************
        '***********************************************
        On Error Resume Next
        ArquivoMdb.Close
        On Error GoTo 0
        AspTipMdb = Chr(34)
        '***********************************************
        ArqMdb = TxtArquivo
        Conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " + ArqMdb + ";Persist Security Info=False;Jet OLEDB:Database" ' Password=" + SenhaMdb
        Set ArquivoMdb = New Connection
        With ArquivoMdb
            .ConnectionString = Conn
            .CursorLocation = adUseClient
            .Open
        End With
        Set Comando = New Command
        '***********************************************
        Arquivo.BeginTrans
        '***********************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " R.Registro AS Registro," + Chr(13)
        SQL = SQL + " R.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " R.Data AS Data"
        SQL = SQL + " FROM SicSocRes R,SicSocResItem I,CadFornecedor F,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE R.WebTx IS NULL" + Chr(13)
        SQL = SQL + " AND   R.Registro=I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   F.CotacaoWeb IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   I.QtdTt > 0" + Chr(13)
        SQL = SQL + PLstSel("A", ListaCotacao, 13, "L", False, "R.Empresa||' '||R.Registro") + Chr(13)
        SQL = SQL + " GROUP BY R.Registro,R.Empresa,R.Data" + Chr(13)
        SQL = SQL + " ORDER BY R.Registro,R.Empresa,R.Data"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Me.Hide
            FrmSicSocRes.Hide
            MsgBox "NÃO EXISTE REGISTRO PARA SEREM EXPORTADOS..." + Chr(13) + Chr(13) + "Verifique !!!" + Chr(13) + Chr(13) + "Se o Fornecedor da direito a Cotação Web ou" + Chr(13) + "Se a Quantidade Total é maior que zero.", vbExclamation, "Atenção !!!"
            FrmSicSocRes.Show
            Me.Show: DoEvents
            On Error Resume Next
            ArquivoMdb.Close
            On Error GoTo 0
            '***********************************************
            Arquivo.CommitTrans
            '***********************************************
            Screen.MousePointer = 0
            Unload Me
            Exit Sub
        End If
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQLMdb = "INSERT INTO Cotacao (" + Chr(13)
                SQLMdb = SQLMdb + " Loja," + Chr(13)
                SQLMdb = SQLMdb + " Data," + Chr(13)
                SQLMdb = SQLMdb + " Chave," + Chr(13)
                SQLMdb = SQLMdb + " Taxa," + Chr(13)
                SQLMdb = SQLMdb + " VariacaoMaxima," + Chr(13)
                SQLMdb = SQLMdb + " VariacaoMinima," + Chr(13)
                SQLMdb = SQLMdb + " DataFechamento," + Chr(13)
                SQLMdb = SQLMdb + " VencedorManual," + Chr(13)
                SQLMdb = SQLMdb + " Variacao)" + Chr(13)
                SQLMdb = SQLMdb + "VALUES (" + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Registro")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("0") + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("0") + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("0") + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(Format(CDate(TblWorkEmp("Data") + 5), "DD/MM/YYYY")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("S") + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("0") + ");"
                SQLExecutarMdb (SQLMdb)
                Comando.Execute
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '***********************************************
        SQL = "SELECT MAX(Chave) FROM Cotacao_Fornecedores"
        SQLExecutarMdb (SQL)
        Set TblCons = Comando.Execute
        ChaveReg = MVal(TblCons(0)) + 1
        Set TblCons = Nothing
        '***********************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " R.Registro AS Cotacao," + Chr(13)
        SQL = SQL + " REPLACE(F.Codigo,'-','') AS Fornecedor," + Chr(13)
        SQL = SQL + " F.Razao AS Nome," + Chr(13)
        SQL = SQL + " F.Senha AS Senha," + Chr(13)
        SQL = SQL + " R.Data AS Data," + Chr(13)
        SQL = SQL + " F.Nome AS Abreviatura " + Chr(13)
        SQL = SQL + " FROM SicSocRes R,CadFornecedor F" + Chr(13)
        SQL = SQL + " WHERE R.WebTx IS NULL" + Chr(13)
        SQL = SQL + " AND   F.CotacaoWeb IS NOT NULL" + Chr(13)
        SQL = SQL + " ORDER BY R.Registro,F.Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '***********************************************
                Nome = Left(TblCons("Nome"), 50)
                Abreviatura = Left(MRight(TblCons("Abreviatura"), " "), 10)
                '***********************************************
                SQLMdb = "INSERT INTO Cotacao_Fornecedores (" + Chr(13)
                SQLMdb = SQLMdb + " Chave," + Chr(13)
                SQLMdb = SQLMdb + " Cotacao," + Chr(13)
                SQLMdb = SQLMdb + " Fornecedor," + Chr(13)
                SQLMdb = SQLMdb + " Nome," + Chr(13)
                SQLMdb = SQLMdb + " Senha," + Chr(13)
                SQLMdb = SQLMdb + " Frete," + Chr(13)
                SQLMdb = SQLMdb + " Abreviatura," + Chr(13)
                SQLMdb = SQLMdb + " Vencimento," + Chr(13)
                SQLMdb = SQLMdb + " Participou)" + Chr(13)
                SQLMdb = SQLMdb + "VALUES ("
                SQLMdb = SQLMdb + MSqlStrMdb(ChaveReg) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Cotacao")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Fornecedor")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(Nome) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Senha")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb("0") + ","
                SQLMdb = SQLMdb + MSqlStrMdb(Abreviatura) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(Format(CDate(Date) + 5, "DD/MM/YYYY")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb("S") + ");"
                SQLExecutarMdb (SQLMdb)
                Comando.Execute
                '***********************************************
                ChaveReg = ChaveReg + 1
                '***********************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing

        '***********************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " R.Registro AS Cotacao, " + Chr(13)
        SQL = SQL + " REPLACE(I.Produto,'-','') AS Codigo," + Chr(13)
        SQL = SQL + " REPLACE(F.Codigo,'-','') AS Fornecedor," + Chr(13)
        SQL = SQL + " P.CustoFinal AS Custo" + Chr(13)
        SQL = SQL + " FROM SicSocRes R,SicSocResItem I,CadFornecedor F,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE R.WebTx IS NULL" + Chr(13)
        SQL = SQL + " AND   R.Registro=I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   F.CotacaoWeb IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   I.QtdTt > 0" + Chr(13)
        SQL = SQL + " ORDER BY F.Nome,F.Codigo,P.Nome,I.Produto" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '***********************************************
                SQLMdb = "INSERT INTO Cotacao_Precos (" + Chr(13)
                SQLMdb = SQLMdb + " Cotacao," + Chr(13)
                SQLMdb = SQLMdb + " Codigo," + Chr(13)
                SQLMdb = SQLMdb + " Fornecedor," + Chr(13)
                SQLMdb = SQLMdb + " Preco," + Chr(13)
                SQLMdb = SQLMdb + " PrecoFinal," + Chr(13)
                SQLMdb = SQLMdb + " Custo)" + Chr(13)
                SQLMdb = SQLMdb + "VALUES ("
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Cotacao")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Codigo")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Fornecedor")) + ","
                SQLMdb = SQLMdb + MSqlStrMdb("R$ 0,00") + ","
                SQLMdb = SQLMdb + MSqlStrMdb("0") + ","
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Custo")) + ");"
                SQLExecutarMdb (SQLMdb)
                Comando.Execute
                '***********************************************
                TblCons.MoveNext
                '***********************************************
            Wend
        End If
        Set TblCons = Nothing
        '***********************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " R.Registro AS Cotacao," + Chr(13)
        SQL = SQL + " REPLACE(I.Produto,'-','') AS Codigo," + Chr(13)
        SQL = SQL + " P.Nome AS Nome," + Chr(13)
        SQL = SQL + " I.QtdTt AS Quantidade," + Chr(13)
        SQL = SQL + " P.Unidade AS Embalagem," + Chr(13)
        SQL = SQL + " P.CompraFator AS CompraFator" + Chr(13)
        SQL = SQL + " FROM SicSocRes R,SicSocResItem I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE R.WebTx IS NULL" + Chr(13)
        SQL = SQL + " AND   R.Registro=I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   I.QtdTt > 0" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '***********************************************
                SQLMdb = "INSERT INTO Cotacao_Produtos (" + Chr(13)
                SQLMdb = SQLMdb + " Cotacao," + Chr(13)
                SQLMdb = SQLMdb + " Codigo," + Chr(13)
                SQLMdb = SQLMdb + " Nome," + Chr(13)
                SQLMdb = SQLMdb + " Quantidade," + Chr(13)
                SQLMdb = SQLMdb + " Unidades," + Chr(13)
                SQLMdb = SQLMdb + " Embalagem," + Chr(13)
                SQLMdb = SQLMdb + " NaoComprar)" + Chr(13)
                SQLMdb = SQLMdb + "VALUES (" + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Cotacao")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Codigo")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Nome")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Quantidade")) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(0) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb(TblCons("Embalagem") + " com " + Trim(PFormat(TblCons("CompraFator"), "9999999#.###"))) + "," + Chr(13)
                SQLMdb = SQLMdb + MSqlStrMdb("N") + ");"
                SQLExecutarMdb (SQLMdb)
                Comando.Execute
                '***********************************************
                TblCons.MoveNext
                '***********************************************
            Wend
        End If
        Set TblCons = Nothing
        On Error Resume Next
        ArquivoMdb.Close
        On Error GoTo 0
        '***********************************************
        SQL = " UPDATE SicSocRes SET WebTx = 'X' WHERE WebTx IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************
        Arquivo.CommitTrans
        '***********************************************
        Screen.MousePointer = 0
        Unload Me
    End If
1000
    Me.Hide
    FrmSicSocRes.Hide
    Me.Hide: Msg = MsgBox("Transmitir agora via FPT os dados para serem disponibilizados no SITE ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!"): Me.Show: DoEvents
    If Msg = vbYes Then
       Arq = "FTP -n -s:" + Chr(34) + "C:\LINNER\WEB.INI" + Chr(34)
       Call MShell(Arq, False)
    End If
    FrmSicSocRes.Show
    Me.Show: DoEvents
    Close
    Kill "C:\LINNER\WEB.INI"
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub Mdb()
    '  SQL = "SELECT * FROM Cotacao"
    '  SQLExecutarMdb (SQL)
    '  Set TblCons = Comando.Execute
    '  If Not (TblCons.EOF) Then
    '  TblConsMdb.MoveFirst
    '  While Not (TblCons.EOF)
    '    Debug.Print TblCons(0), TblCons(1)
    '  '      Me.Caption = TblCons("Codigo") + "-" + TblCons("Fantasia")
    '  '      SQLMdb = "INSERT INTO Loja (Codigo,Nome) "
    '  '      SQLMdb = SQLMdb + "VALUES ("
    '  '      SQLMdb = SQLMdb + AspTipMdb + TblCons("Codigo") + AspTipMdb + ","
    '  '      SQLMdb = SQLMdb + AspTipMdb + TblCons("Fantasia") + AspTipMdb + ")"
    '  '      SQLExecutarMdb (SQLMdb)
    '  '      Comando.Execute
    '         TblCons.MoveNext
    '  '
    '    Wend
    '  Set TblCons = Nothing
    '
    '
    '    '  SQLMdb = "DELETE FROM Loja"
    '  '  SQLExecutarMdb (SQLMdb)
    '  '  Comando.Execute
    '
    '
    '
    '  '  '----------------------------------------------
    '  '  SQLMdb = "DELETE FROM Produto"
    '  '  SQLExecutarMdb (SQLMdb)
    '  '  Comando.Execute
    '  '  '----------------------------------------------
    '  '  SQL = "SELECT * FROM CadProduto WHERE Especie = " + AspTip + "4" + AspTip + " ORDER BY Codigo"
    '  '  SQLExecutar (SQL)
    '  '  Set TblCons = Comando.Execute
    '  '  TblCons.MoveFirst
    '  '  While Not (TblCons.EOF)
    '  '      Nome = Trim(TblCons("Nome"))
    '  '      NomeReduzido = Trim(TblCons("NomeReduzido"))
    '  '      If Right(Nome, 1) = "*" Then
    '  '          Me.Caption = TblCons("Codigo") + "-" + TblCons("NomeReduzido")
    '  '          SQLMdb = "INSERT INTO Produto (Codigo,Nome) "
    '  '          SQLMdb = SQLMdb + "VALUES ("
    '  '          SQLMdb = SQLMdb + AspTipMdb + Left(TblCons("Codigo"), 5) + AspTipMdb + ","
    '  '          SQLMdb = SQLMdb + AspTipMdb + NomeReduzido + AspTipMdb + ")"
    '  '          SQLExecutarMdb (SQLMdb)
    '  '          Comando.Execute
    '  '       End If
    '  '
    '
    '
    '                TblCons.MoveNext
    '            Wend
    '        End If
    '        Set TblCons = Nothing
    '           FrmSelMsgBox.Show vbModal
    '           If Transfer = "" Then Exit Sub
    '           Assoc = MFormat(Transfer, "####")
    '           '-------------------------------------------------------------------------------
    '           SQL = "SELECT * FROM SicCotVinc WHERE Associado = " + MSqlStr(Assoc) + "ORDER BY Registro "
    '           Set TblCons = AbreTabela.SqlSELECT(SQL)
    '           Check = True: Sort = True
    '           If Check = False And Sort = False Then LstIdx = 0
    '           If Check = True And Sort = False Then LstIdx = 1
    '           If Check = False And Sort = True Then LstIdx = 2
    '           If Check = True And Sort = True Then LstIdx = 3
    '           '-------------------------------------------------------------------------------
    '           FrmSelMsgBox.LblSelecao.Caption = "CÓDIGO DA TABELA"
    '           FrmSelMsgBox.Lista(LstIdx).Clear
    '           If Not (TblCons.EOF) Then
    '               TblCons.MoveFirst
    '               While Not (TblCons.EOF)
    '                   FrmSelMsgBox.Lista(LstIdx).AddItem (TblCons("Registro") + " " + TblCons("Descricao"))
    '                   TblCons.MoveNext
    '               Wend
    '           End If
    '           Set TblCons = Nothing
    '           FrmSelMsgBox.Show vbModal
    '           If Transfer = "" Then Exit Sub
    '           '-------------------------------------------------------------------------------
    '            TbsBas = Replace(Transfer, " ", ",")
    '            '-------------------------------------------------------------------------------
    '            Tbs = ""
    '            Tabela = ""
    '            For A = 1 To Len(TbsBas)
    '                If Mid(TbsBas, A, 1) = "," Then
    '                   If Len(Tabela) > 0 Then Tabela = Tabela + ","
    '                   Tabela = Tabela + MSqlStr(MFormat(Tbs, "###"))
    '                   Tbs = ""
    '                Else
    '                   Tbs = Tbs + Mid(TbsBas, A, 1)
    '                End If
    '            Next A
    '            If Len(Tabela) > 0 Then Tabela = Tabela + ","
    '            Tabela = Tabela + MSqlStr(MFormat(Tbs, "###"))
    '            '-------------------------------------------------------------------------------
    '            If Tabela = "" Then Exit Sub
    '        End If
    '        Screen.MousePointer = vbHourglass
    '
    '
    '
    '
    '
    '
    '
    '
    '    '***********************************************
    '    '**************** ARQUIVO MDB ******************
    '    '***********************************************
    '    On Error Resume Next
    '    ArquivoMdb.Close
    '    On Error GoTo 0
    '    AspTipMdb = Chr(34)
    '    '***********************************************
    '    ArqMdb = "F:\BaseCotacao.Mdb"
    '    Conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " + ArqMdb + ";Persist Security Info=False;Jet OLEDB:Database" ' Password=" + SenhaMdb
    '    Set ArquivoMdb = New Connection
    '    With ArquivoMdb
    '        .ConnectionString = Conn
    '        .CursorLocation = adUseClient
    '        .Open
    '    End With
    '    Set Comando = New Command
    '    '***********************************************
    '  '  '----------------------------------------------
    '  SQL = "SELECT * FROM Cotacao"
    '  SQLExecutarMdb (SQL)
    '  Set TblCons = Comando.Execute
    '  If Not (TblCons.EOF) Then
    '  TblConsMdb.MoveFirst
    '  While Not (TblCons.EOF)
    '    Debug.Print TblCons(0), TblCons(1)
    '  '      Me.Caption = TblCons("Codigo") + "-" + TblCons("Fantasia")
    '  '      SQLMdb = "INSERT INTO Loja (Codigo,Nome) "
    '  '      SQLMdb = SQLMdb + "VALUES ("
    '  '      SQLMdb = SQLMdb + AspTipMdb + TblCons("Codigo") + AspTipMdb + ","
    '  '      SQLMdb = SQLMdb + AspTipMdb + TblCons("Fantasia") + AspTipMdb + ")"
    '  '      SQLExecutarMdb (SQLMdb)
    '  '      Comando.Execute
    '         TblCons.MoveNext
    '  '
    '    Wend
    '  Set TblCons = Nothing
    '
    '
    '    '  SQLMdb = "DELETE FROM Loja"
    '  '  SQLExecutarMdb (SQLMdb)
    '  '  Comando.Execute
    '
    '
    '
    '  '  '----------------------------------------------
    '  '  SQLMdb = "DELETE FROM Produto"
    '  '  SQLExecutarMdb (SQLMdb)
    '  '  Comando.Execute
    '  '  '----------------------------------------------
    '  '  SQL = "SELECT * FROM CadProduto WHERE Especie = " + AspTip + "4" + AspTip + " ORDER BY Codigo"
    '  '  SQLExecutar (SQL)
    '  '  Set TblCons = Comando.Execute
    '  '  TblCons.MoveFirst
    '  '  While Not (TblCons.EOF)
    '  '      Nome = Trim(TblCons("Nome"))
    '  '      NomeReduzido = Trim(TblCons("NomeReduzido"))
    '  '      If Right(Nome, 1) = "*" Then
    '  '          Me.Caption = TblCons("Codigo") + "-" + TblCons("NomeReduzido")
    '  '          SQLMdb = "INSERT INTO Produto (Codigo,Nome) "
    '  '          SQLMdb = SQLMdb + "VALUES ("
    '  '          SQLMdb = SQLMdb + AspTipMdb + Left(TblCons("Codigo"), 5) + AspTipMdb + ","
    '  '          SQLMdb = SQLMdb + AspTipMdb + NomeReduzido + AspTipMdb + ")"
    '  '          SQLExecutarMdb (SQLMdb)
    '  '          Comando.Execute
    '  '       End If
    '  '       TblCons.MoveNext
    '  '  Wend
    '  '  Set TblCons = Nothing
    '  '  ArqOrigem = "F:\Integrado\" + CaminhoOracle + "\VendaVarejo\Palm\Ceasa1\Palm.Mdb"
    '  '  ArqDestino = "F:\Integrado\" + CaminhoOracle + "\VendaVarejo\Palm\Ceasa2\Palm.Mdb"
    '  '  ArquivoMdb.Close
    '  '  FileCopy ArqOrigem, ArqDestino
    '  '  '***********************************************
    '  '  '**************** ARQUIVO MDB ******************
    '  '  '***********************************************
    '  '  AspTipMdb = Chr(34)
    '  '  '***********************************************
    '  '  ArqMdb = "F:\Integrado\" + CaminhoOracle + "\VendaVarejo\Palm\Ceasa1\Palm.Mdb"
    '  '  Conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " + ArqMdb + ";Persist Security Info=False;Jet OLEDB:Database" ' Password=" + SenhaMdb
    '  '  Set ArquivoMdb = New Connection
    '  '  With ArquivoMdb
    '  '      .ConnectionString = Conn
    '  '      .CursorLocation = adUseClient
    '  '      .Open
    '  '  End With
    '  '  Set Comando = New Command
    '***********************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub



