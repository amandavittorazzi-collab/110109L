VERSION 5.00
Begin VB.Form FrmSicSocWebRx 
   Caption         =   "Importação das Cotações WEB"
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
   Icon            =   "FrmSicSocWebRx.frx":0000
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
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   210
         Left            =   4050
         TabIndex        =   7
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   510
         Width           =   160
      End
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
         Picture         =   "FrmSicSocWebRx.frx":058A
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5400
         Width           =   5500
      End
      Begin VB.CommandButton CmdOK 
         Height          =   900
         Left            =   120
         Picture         =   "FrmSicSocWebRx.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5400
         Width           =   5500
      End
      Begin VB.Image Image4 
         Height          =   4000
         Left            =   7600
         Picture         =   "FrmSicSocWebRx.frx":0B9E
         Stretch         =   -1  'True
         Top             =   500
         Width           =   3500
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
         Left            =   4020
         TabIndex        =   6
         Top             =   495
         Width           =   3300
      End
      Begin VB.Image Image2 
         Height          =   645
         Left            =   400
         Picture         =   "FrmSicSocWebRx.frx":733C
         Stretch         =   -1  'True
         Top             =   3840
         Width           =   645
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4005
         Left            =   300
         Picture         =   "FrmSicSocWebRx.frx":C032
         Stretch         =   -1  'True
         Top             =   500
         Width           =   3495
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
   End
End
Attribute VB_Name = "FrmSicSocWebRx"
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
    CmdOK.Enabled = False
    CmdCancel.Enabled = False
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
    Print #1, "DIR"
    Print #1, "CD DADOS"
    Print #1, "CD COTACAO"
    Print #1, "CD CLIENTES"
    Print #1, "CD " + PastaWeb
    Print #1, "GET BASECOTACAO.MDB F:\INTEGRADO\COTACAOWEB\BASECOTACAO.MDB"
    Print #1, "CLOSE"
    Print #1, "BYE"
    Close #1
    '***********************************************
    Me.Hide
    FrmSicSocRes.Hide
    Me.Hide: Msg = MsgBox("Receber agora via FPT os dados que foram disponibilizados no SITE ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!"): Me.Show: DoEvents
    Me.Show: DoEvents
    If Msg = vbYes Then
       SQL = "SELECT COUNT(*) FROM SicSocRes WHERE  WebRx  IS NULL"
       SQL = SQL + PLstSel("A", ListaCotacao, 13, "L", False, "Empresa||' '||Registro")
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       If TblCons(0) = 0 Then
           Me.Hide
           MsgBox "Não Existe Cotações com Flag WEBRX NULO", vbCritical, "Atenção !!!"
           Set TblCons = Nothing
           GoTo 1000
       End If
       Set TblCons = Nothing
       '***********************************************
       Screen.MousePointer = vbHourglass
       '***********************************************
       Arq = "FTP -n -s:" + Chr(34) + "C:\LINNER\WEB.INI" + Chr(34)
       Call MShell(Arq, False)
       '***********************************************
       RegCot = "": DoEvents
       SQL = "SELECT Registro FROM SicSocRes WHERE  WebRx  IS NULL"
       SQL = SQL + PLstSel("A", ListaCotacao, 13, "L", False, "Empresa||' '||Registro")
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               RegCot = RegCot + CStr(MVal(TblCons(0))) + ","
               TblCons.MoveNext
            Wend
       End If
       Set TblCons = Nothing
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
        SQL = " DROP TABLE " + UsuarioOracle + ".WEBTMP"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".WEBTMP  (REGISTRO  VARCHAR(10))"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************
        SQL = " CREATE INDEX IX_WEBTMP ON " + UsuarioOracle + ".WEBTMP (REGISTRO) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQLMdb = " SELECT" + Chr(13)
        SQLMdb = SQLMdb + " Cotacao,Codigo,Fornecedor,Preco" + Chr(13)
        SQLMdb = SQLMdb + " FROM Cotacao_Precos" + Chr(13)
        SQLMdb = SQLMdb + " WHERE Cotacao IN (" + Left(RegCot, Len(RegCot) - 1) + ");"
        SQLExecutarMdb (SQLMdb)
        Set TblConsMdb = Comando.Execute
        If Not (TblConsMdb.EOF) Then
            TblConsMdb.MoveFirst
            While Not (TblConsMdb.EOF)
                Registro = PFormat(TblConsMdb("Cotacao"), "##########")
                Produto = PFormat(TblConsMdb("Codigo"), "#####-#")
                Fornecedor = PFormat(TblConsMdb("Fornecedor"), "#####-#")
                Preco = MVal(TblConsMdb("Preco"))
                If Preco > 0 Then
                    '****************************************************************************************************************************
                    SQLMdb = " SELECT" + Chr(13)
                    SQLMdb = SQLMdb + " Quantidade" + Chr(13)
                    SQLMdb = SQLMdb + " FROM Cotacao_Produtos" + Chr(13)
                    SQLMdb = SQLMdb + " WHERE Cotacao = " + MSqlNumMdb(TblConsMdb("Cotacao")) + Chr(13)
                    SQLMdb = SQLMdb + " AND   Codigo = " + MSqlNumMdb(TblConsMdb("Codigo")) + ";"
                    SQLExecutarMdb (SQLMdb)
                    Set TblConsQtqMdb = Comando.Execute
                    If TblConsQtqMdb.EOF Then
                       Quantidade = 0
                    Else
                       Quantidade = MVal(TblConsQtqMdb("Quantidade"))
                    End If
                    Set TblConsQtqMdb = Nothing
                    '****************************************************************************************************************************
                    If Quantidade > 0 Then
                        '************************************************************************************************************************
                         Total = Preco
                        '************************************************************************************************************************
                         SQL = " SELECT Registro FROM SicSocResCot"
                         SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                         SQL = SQL + " AND   Produto = " + MSqlStr(Produto)
                         SQL = SQL + " AND   Fornecedor = " + MSqlStr(Fornecedor)
                         Set TblCons = AbreTabela.SqlSELECT(SQL)
                         If TblCons.EOF Then
                             SQL = "INSERT INTO SicSocResCot (" + Chr(13)
                             SQL = SQL + "Registro" + ", " + Chr(13)
                             SQL = SQL + "Fornecedor" + ", " + Chr(13)
                             SQL = SQL + "Produto" + ", " + Chr(13)
                             SQL = SQL + "QtdMin" + ", " + Chr(13)
                             SQL = SQL + "Unitario" + ", " + Chr(13)
                             SQL = SQL + "Frete" + ", " + Chr(13)
                             SQL = SQL + "Encargos" + ", " + Chr(13)
                             SQL = SQL + "Total" + ", " + Chr(13)
                             SQL = SQL + "DifIcms " + ", " + Chr(13)
                             SQL = SQL + "Ordem   " + ") " + Chr(13)
                             SQL = SQL + "VALUES ( " + Chr(13)
                             SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)
                             SQL = SQL + MSqlStr(Fornecedor) + ", " + Chr(13)
                             SQL = SQL + MSqlStr(Produto) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Quantidade) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Preco) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Total) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ")"
                             AbreTabela.SqlSELECT (SQL)
                          Else
                             SQL = " UPDATE SicSocResCot SET" + Chr(13)
                             SQL = SQL + " QtdMin = " + MSqlNum(Quantidade) + "," + Chr(13)
                             SQL = SQL + " Unitario = " + MSqlNum(Preco) + "," + Chr(13)
                             SQL = SQL + " Total = " + MSqlNum(Total) + Chr(13)
                             SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                             SQL = SQL + " AND   Produto = " + MSqlStr(Produto) + Chr(13)
                             SQL = SQL + " AND   Fornecedor = " + MSqlStr(Fornecedor)
                             AbreTabela.SqlSELECT (SQL)
                         End If
                         Set TblCons = Nothing
                         '***********************************************
                         SQL = " SELECT Registro FROM SicSocResTom"
                         SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                         SQL = SQL + " AND   Produto = " + MSqlStr(Produto)
                         SQL = SQL + " AND   Fornecedor = " + MSqlStr(Fornecedor)
                         Set TblCons = AbreTabela.SqlSELECT(SQL)
                         If TblCons.EOF Then
                             SQL = "INSERT INTO SicSocResTom (" + Chr(13)
                             SQL = SQL + "Registro" + ", " + Chr(13)
                             SQL = SQL + "Fornecedor" + ", " + Chr(13)
                             SQL = SQL + "Produto" + ", " + Chr(13)
                             SQL = SQL + "Qtd" + ", " + Chr(13)
                             SQL = SQL + "QtdMin" + ", " + Chr(13)
                             SQL = SQL + "Unitario" + ", " + Chr(13)
                             SQL = SQL + "Frete" + ", " + Chr(13)
                             SQL = SQL + "Encargos" + ", " + Chr(13)
                             SQL = SQL + "Total" + ", " + Chr(13)
                             SQL = SQL + "DifIcms " + ", " + Chr(13)
                             SQL = SQL + "Ordem   " + ") " + Chr(13)
                             SQL = SQL + "VALUES ( " + Chr(13)
                             SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)
                             SQL = SQL + MSqlStr(Fornecedor) + ", " + Chr(13)
                             SQL = SQL + MSqlStr(Produto) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)
                             SQL = SQL + MSqlNum(Quantidade) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Preco) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(Total) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                             SQL = SQL + MSqlNum(0) + ")"
                             AbreTabela.SqlSELECT (SQL)
                          Else
                            SQL = " UPDATE SicSocResTom SET" + Chr(13)
                            SQL = SQL + " Qtd = " + MSqlNum(Quantidade) + "," + Chr(13)
                            SQL = SQL + " QtdMin = " + MSqlNum(Quantidade) + "," + Chr(13)
                            SQL = SQL + " Unitario = " + MSqlNum(Preco) + "," + Chr(13)
                            SQL = SQL + " Total = " + MSqlNum(Total) + Chr(13)
                            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                            SQL = SQL + " AND   Produto = " + MSqlStr(Produto) + Chr(13)
                            SQL = SQL + " AND   Fornecedor = " + MSqlStr(Fornecedor)
                            AbreTabela.SqlSELECT (SQL)
                         End If
                         '***********************************************
                         SQL = " INSERT INTO  " + UsuarioOracle + ".WEBTMP (Registro) VALUES (" + MSqlStr(Registro) + ")"
                         AbreTabela.SqlSELECT (SQL)
                         '***********************************************
                    End If
                End If
                '***********************************************
                TblConsMdb.MoveNext
            Wend
        End If
        Set TblConsMdb = Nothing
        '***********************************************
        SQL = " UPDATE SicSocRes SET WebRx = 'X' WHERE Registro IN (SELECT REGISTRO FROM " + UsuarioOracle + ".WEBTMP)"
        AbreTabela.SqlSELECT (SQL)
        '***********************************************
        Arquivo.CommitTrans
        '***********************************************
        Screen.MousePointer = 0
        '***********************************************
        Unload Me
    End If
1000
    FrmSicSocRes.Show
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




