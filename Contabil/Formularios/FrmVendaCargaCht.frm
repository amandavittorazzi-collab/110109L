VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVendaCargaCht 
   Caption         =   "Importar - ChequeCht"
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
   Icon            =   "FrmVendaCargaCht.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   11385
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   6030
         Picture         =   "FrmVendaCargaCht.frx":030C
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   4860
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Efetivar"
         Height          =   1000
         Left            =   270
         Picture         =   "FrmVendaCargaCht.frx":0616
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   4860
         Width           =   5000
      End
      Begin VB.TextBox TxtLoja 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2190
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1110
         Width           =   435
      End
      Begin VB.TextBox TxtDataBase 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1350
         MaxLength       =   10
         TabIndex        =   4
         Top             =   1410
         Width           =   1275
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   240
         Top             =   3840
         Width           =   10785
         _ExtentX        =   19024
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmVendaCargaCht.frx":0EE0
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2670
         Left            =   8250
         Picture         =   "FrmVendaCargaCht.frx":0EFC
         Stretch         =   -1  'True
         Top             =   240
         Width           =   2760
      End
      Begin VB.Label LblCaminho 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   240
         TabIndex        =   5
         Top             =   3120
         Width           =   10785
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Empresa :"
         Height          =   210
         Left            =   450
         TabIndex        =   1
         Top             =   1170
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Data :"
         Height          =   210
         Left            =   450
         TabIndex        =   3
         Top             =   1470
         Width           =   420
      End
   End
End
Attribute VB_Name = "FrmVendaCargaCht"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim AA
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    If TxtLoja = "" Then TxtLoja = TblWorkEmp("Empresa")
    TxtDataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    Termometro.Visible = False
    TxtLoja.SetFocus
End Sub
Private Sub Importar()
    Dim Regs As String
    Dim Registro As Double
    Dim Cartao As String
    Dim Checkout As String
    Dim DataImp As String
    Dim ContLinha As Integer
    Dim OkImp As Boolean
    '****************************************************************************************************************************
    Dim Finalizador(99) As String
    Dim FinalizadorTot(99) As Double
    Dim FinalizadorQtd As Integer
    '****************************************************************************************************************************
    '********************************************* LOJA *************************************************************************
    '****************************************************************************************************************************
    DataImp = Format(TxtDataBase, "DDMMYY")
    Loja = TxtLoja
    MascTip = "##": MascCpo = TxtLoja + 50: Mascara: LojaCartao = MascRet
    '****************************************************************************************************************************
    LblCaminho = UCase("F:\CHT\" + Loja + DataImp + ".CHT")
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja importar o movimento do " + LblCaminho, vbQuestion + vbYesNo, "Atenção!")
    Me.Show
    DoEvents
    If Msg = vbNo Then
        TxtLoja.SetFocus
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Visible = True
    '****************************************************************************************************************************
    For A = 1 To 99
        Finalizador(A) = ""
        FinalizadorTot(A) = 0
        FinalizadorQtd = 0
    Next A
    '****************************************************************************************************************************
    Open "C:\Linner\Cht.Log" For Output As #1
    ChNum = 0
    '****************************************************************************************************************************
    Arq = UCase("F:\CHT\" + Loja + DataImp + ".CHT")
    OkImp = False
    If ArquivExiste(Arq) Then
        Tam = FileLen(Arq)
        Termometro.Min = 0
        Termometro.Max = Tam + 1
        Termometro.Value = 0
        Open Arq For Input Access Read Shared As #50
        While Not (EOF(50))
            Line Input #50, Wz$
            If Termometro.Value + Len(Wz$) <= Termometro.Max Then
                Termometro.Value = Termometro.Value + Len(Wz$)
            End If
            '********************************************************************************************************************
            If Left(Wz$, 1) = "4" Then
                For AA = 1 To FinalizadorQtd
                    If Left(Wz$, 2) = Finalizador(AA) Then
                        FinalizadorTot(AA) = FinalizadorTot(AA) + Val(Mid(Wz$, 14, 13))
                        GoTo 50
                    End If
                Next AA
                Finalizador(AA) = Left(Wz$, 2)
                FinalizadorTot(AA) = Val(Mid(Wz$, 14, 13))
                FinalizadorQtd = AA
            End If
50
            '********************************************************************************************************************
            If Left(Wz$, 13) = "43CHEQUE PRE:" Or Left(Wz$, 9) = "44CHEQUE:" Then
                '****************************************************************************************************************
                ChequeBanco = Mid(Wz$, 27, 3)
                MascTip = "###": MascCpo = ChequeBanco: Mascara: ChequeBanco = MascRet
                ChequeVencimento = Mid(Wz$, 30, 6)
                ChequeVencimento = Replace(ChequeVencimento, "A", "0")
                ChequeVencimento = Replace(ChequeVencimento, "B", "1")
                ChequeVencimento = PFormat(ChequeVencimento, "##/##/####")
                ChequeNumero = Mid(Wz$, 86, 6)
                MascTip = "########": MascCpo = ChequeNumero: Mascara: ChequeNumero = MascRet
                ChequeAgencia = Mid(Wz$, 36, 4)
                MascTip = "#######": MascCpo = ChequeAgencia: Mascara: ChequeAgencia = MascRet
                ChequeConta = Mid(Wz$, 45, 10)
                MascTip = "##########": MascCpo = ChequeConta: Mascara: ChequeConta = MascRet
                ChequeValor = Val(Mid(Wz$, 14, 13))
                ChequeCnpjCpf = Mid(Wz$, 56, 14)
                MascTip = "##############": MascCpo = ChequeCnpjCpf: Mascara: ChequeCnpjCpf = MascRet
                ChequeCpfResponsavel = Mid(Wz$, 72, 14)
                MascTip = "##############": MascCpo = ChequeCpfResponsavel: Mascara: ChequeCpfResponsavel = MascRet
                Serasa = Mid(Wz$, 96, 4)
                ChequeOperResponsavel = Mid(Wz, 70, 2)
                '****************************************************************************************************************
                'TESTA CGCCPF
                '****************************************************************************************************************
                SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + MSqlStr(ChequeCnpjCpf)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    Cartao = PSqlRegSeq("CadCliente")
                    '************************************************************************************************************
                    'INCLUINDO
                    '************************************************************************************************************
                    SQL = "INSERT INTO CadCliente(" + Chr(13)
                    SQL = SQL + "Cartao , " + Chr(13)
                    SQL = SQL + "CgcCpf , " + Chr(13)
                    SQL = SQL + "Cep , " + Chr(13)
                    SQL = SQL + "Nome , " + Chr(13)
                    SQL = SQL + "Loja , " + Chr(13)
                    SQL = SQL + "Tipo , " + Chr(13)
                    SQL = SQL + "Observacao , " + Chr(13)
                    SQL = SQL + "Inclusao, " + Chr(13)
                    SQL = SQL + "UltimaAlteracao) " + Chr(13)
                    SQL = SQL + "VALUES( " + Chr(13)
                    SQL = SQL + MSqlStr(Cartao) + " ," + Chr(13)
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA") + " ," + Chr(13)
                    SQL = SQL + MSqlStr(Loja) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA PELO CHECKOUT " + Checkout) + " ," + Chr(13)
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara
                    SQL = SQL + MascRetSql + " ," + Chr(13)
                    SQL = SQL + MascRetSql + " )" + Chr(13)
                    SQL = Replace(SQL, "''", "'")
                    AbreTabela.SqlSELECT (SQL)
                    ClienteCartao = Cartao
                    Nome = "INCLUIDO DIRETAMENTE PELO SISTEMA"
                Else
                    ClienteCartao = TblCons("Cartao")
                    Nome = TblCons("Nome")
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                'TESTA CGCCPF RESPONSAVEL
                '****************************************************************************************************************
                NomeResp = Nome
                ClienteCartaoResponsavel = ClienteCartao
                If ChequeCpfResponsavel <> ChequeCnpjCpf Then
                    SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + MSqlStr(ChequeCpfResponsavel)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        If TblCons.EOF Then
                            Set TblCons = Nothing
                            '****************************************************************************************************
                            Cartao = PSqlRegSeq("CadCliente")
                            '****************************************************************************************************
                        End If
                        '********************************************************************************************************
                        'INCLUINDO
                        '********************************************************************************************************
                        SQL = "INSERT INTO CadCliente(" + Chr(13)
                        SQL = SQL + "Cartao , " + Chr(13)
                        SQL = SQL + "CgcCpf , " + Chr(13)
                        SQL = SQL + "Cep , " + Chr(13)
                        SQL = SQL + "Nome , " + Chr(13)
                        SQL = SQL + "Loja , " + Chr(13)
                        SQL = SQL + "Tipo , " + Chr(13)
                        SQL = SQL + "Observacao , " + Chr(13)
                        SQL = SQL + "Inclusao, " + Chr(13)
                        SQL = SQL + "UltimaAlteracao) " + Chr(13)
                        SQL = SQL + "VALUES( " + Chr(13)
                        SQL = SQL + MSqlStr(Cartao) + " ," + Chr(13)
                        SQL = SQL + MSqlStr(ChequeCpfResponsavel) + " ," + Chr(13)
                        SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
                        SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA") + " ," + Chr(13)
                        SQL = SQL + MSqlStr(Loja) + " ," + Chr(13)
                        SQL = SQL + MSqlStr("00") + " ," + Chr(13)
                        SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA PELO CHECKOUT " + Checkout) + " ," + Chr(13)
                        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara
                        SQL = SQL + MascRetSql + " ," + Chr(13)
                        SQL = SQL + MascRetSql + " )" + Chr(13)
                        SQL = Replace(SQL, "''", "'")
                        AbreTabela.SqlSELECT (SQL)
                        ClienteCartaoResponsavel = Cartao
                        NomeResp = "INCLUIDO DIRETAMENTE PELO SISTEMA"
                    Else
                        ClienteCartaoResponsavel = TblCons("Cartao")
                        NomeResp = TblCons("Nome")
                    End If
                    Set TblCons = Nothing
                End If
                '****************************************************************************************************************
                'ATUALIZA DATA DO SERASA
                '****************************************************************************************************************
                If Val(Serasa) = 0 Then
                    SQLSerasa = " UPDATE CadCLiente SET Serasa = " + MSqlDat(TxtDataBase) + Chr(13)
                    SQLSerasa = SQLSerasa + " WHERE CgcCpf =" + MSqlStr(ChequeCnpjCpf)
                    AbreTabela.SqlSELECT (SQLSerasa)
                End If
                '****************************************************************************************************************
                ExisteUk = ""
                ExisteOk = ""
                '****************************************************************************************************************
                SQL = "SELECT Registro FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE CnpjCpf =" + MSqlStr(ChequeCnpjCpf) + Chr(13)
                SQL = SQL + " AND   Documento =" + MSqlStr(ChequeNumero) + Chr(13)
                SQL = SQL + " AND   Banco =" + MSqlStr(ChequeBanco) + Chr(13)
                SQL = SQL + " AND   Agencia =" + MSqlStr(ChequeAgencia) + Chr(13)
                SQL = SQL + " AND   Emissao =" + MSqlDat(TxtDataBase) + Chr(13)
                SQL = SQL + " AND   Vencimento =" + MSqlDat(ChequeVencimento) + Chr(13)
                SQL = SQL + " AND   Valor =" + MSqlNum(ChequeValor)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   '*************************************************************************************************************
                   RegistroUk = TblCons("Registro")
                   ExisteUk = " CnpjCpf:" + ChequeCnpjCpf
                   ExisteUk = ExisteUk + " Documento:" + ChequeNumero
                   ExisteUk = ExisteUk + " Banco:" + ChequeBanco
                   ExisteUk = ExisteUk + " Agencia:" + ChequeAgencia
                   ExisteUk = ExisteUk + " Emissão:" + TxtDataBase
                   ExisteUk = ExisteUk + " Valor:" + PFormat(ChequeValor, "99999999#,##")
                   '*************************************************************************************************************
                Else
                   '*************************************************************************************************************
                   RegistroUk = ""
                   ExisteUk = ""
                   '*************************************************************************************************************
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = "SELECT Registro FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE Documento =" + MSqlStr(ChequeNumero) + Chr(13)
                SQL = SQL + " AND Banco =" + MSqlStr(ChequeBanco) + Chr(13)
                SQL = SQL + " AND Agencia =" + MSqlStr(ChequeAgencia) + Chr(13)
                SQL = SQL + " AND Conta =" + MSqlStr(ChequeConta)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                ExisteOk = "Documento:" + ChequeNumero
                ExisteOk = ExisteOk + " Banco:" + ChequeBanco
                ExisteOk = ExisteOk + " Agencia:" + ChequeAgencia
                ExisteOk = ExisteOk + " Conta:" + ChequeConta
                '****************************************************************************************************************
                ChNum = ChNum + 1
                MascTip = "###": MascCpo = ChNum: Mascara: ChNum = MascRet
                Print #1, "CH.NUM: "; ChNum; " ";
                Print #1, " Especie = CH ";
                Print #1, " Documento = "; ChequeNumero; " ";
                Print #1, " Banco = "; ChequeNumero; " ";
                Print #1, " Agencia = "; ChequeAgencia; " ";
                Print #1, " Conta = "; ChequeConta; " ";
                Print #1, " Emissao = "; TxtDataBase; " ";
                Print #1, " Valor = "; PFormat(ChequeValor, "99999999#,##"); " ";
                If TblCons.EOF And ExisteUk = "" Then
                    If RegistroExiste("CobBanco", "Codigo", ChequeBanco) = False Then SQL = "INSERT INTO CobBanco(Codigo,Nome,Fantasia) VALUES (" + MSqlStr(ChequeBanco) + ",'NÃO DEFINIDO','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
                    SQL = "INSERT INTO CobDoc (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Entrada" + ", " + Chr(13)
                    SQL = SQL + "Lote" + ", " + Chr(13)
                    SQL = SQL + "Loja" + ", " + Chr(13)
                    SQL = SQL + "Checkout" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "Especie" + ", " + Chr(13)
                    SQL = SQL + "Banco" + ", " + Chr(13)
                    SQL = SQL + "Agencia" + ", " + Chr(13)
                    SQL = SQL + "Conta" + ", " + Chr(13)
                    SQL = SQL + "Nome" + ", " + Chr(13)
                    SQL = SQL + "Observacao" + ", " + Chr(13)
                    SQL = SQL + "Emissao" + ", " + Chr(13)
                    SQL = SQL + "Vencimento" + ", " + Chr(13)
                    SQL = SQL + "Pagamento" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "Cobrador" + ", " + Chr(13)
                    SQL = SQL + "Alinea" + ", " + Chr(13)
                    SQL = SQL + "Transmitido" + ", " + Chr(13)
                    SQL = SQL + "Efetivado" + ", " + Chr(13)
                    SQL = SQL + "Financeiro" + ", " + Chr(13)
                    SQL = SQL + "Alterado" + ", " + Chr(13)
                    SQL = SQL + "CnpjCpf" + ", " + Chr(13)
                    SQL = SQL + "Cartao" + ", " + Chr(13)
                    SQL = SQL + "CnpjCpfResponsavel" + "," + Chr(13)
                    SQL = SQL + "Responsavel" + ") " + Chr(13)
                    SQL = SQL + " VALUES( " + Chr(13)
                    Registro = PSqlRegSeq("CobDoc")
                    SQL = SQL + MSqlStr(MFormat(Registro, "{##########}")) + ", " + Chr(13)                                      'REGISTRO
                    SQL = SQL + MSqlDat(TxtDataBase) + ", " + Chr(13)                                                            'ENTRADA
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                                   'LOTE
                    SQL = SQL + MSqlStr(Loja) + ", " + Chr(13)                                                                   'LOJA
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                                   'CHECKOUT
                    SQL = SQL + MSqlStr(ChequeNumero) + ", " + Chr(13)                                                           'DOCUMENTO
                    SQL = SQL + MSqlStr("CH") + ", " + Chr(13)                                                                   'ESPECIE
                    SQL = SQL + MSqlStr(ChequeBanco) + ", " + Chr(13)                                                            'BANCO
                    SQL = SQL + MSqlStr(ChequeAgencia) + ", " + Chr(13)                                                          'AGENCIA
                    SQL = SQL + MSqlStr(ChequeConta) + ", " + Chr(13)                                                            'CONTA
                    SQL = SQL + MSqlStr(Left(Nome, 30)) + ", " + Chr(13)                                                         'NOME
                    SQL = SQL + MSqlStr(Left(NomeResp + Space(24), 24) + " OP:" + ChequeOperResponsavel) + ", " + Chr(13)        'OBSERVACAO
                    SQL = SQL + MSqlDat(TxtDataBase) + ", " + Chr(13)                                                            'EMISSAO
                    SQL = SQL + MSqlDat(ChequeVencimento) + ", " + Chr(13)                                                       'VENCIMENTO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                                          'PAGAMENTO
                    SQL = SQL + MSqlNum(ChequeValor) + ", " + Chr(13)                                                            'VALOR
                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                                                   'COBRADOR
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                                                   'ALINEA
                    SQL = SQL + "Null" + ", " + Chr(13)                                                                          'TRANSMITIDO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                                          'EFETIVADO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                                          'FINANCEIRO
                    SQL = SQL + MSqlDat(Date) + ", " + Chr(13)                                                                   'ALTERADO
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + ", " + Chr(13)                                                          'CNPJCPFCHEQUE
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)                                                          'CARTAO
                    SQL = SQL + MSqlStr(ChequeCpfResponsavel) + ", " + Chr(13)                                                   'CNPJCPFRESPONSAVEL
                    SQL = SQL + MSqlStr(ClienteCartaoResponsavel) + ") " + Chr(13)                                               'CARTAORESPONSAVEL
                    SQL = Replace(SQL, "''", "'")
                    AbreTabela.SqlSELECT (SQL)
                    Print #1, Tab(150); " Registro:"; Registro; " <<<<--INCLUIDO  ";
                    '****************************************************************************************************************
                    ExisteUk = ""
                    ExisteOk = ""
                    '****************************************************************************************************************
                Else
                    If ExisteUk = "" Then
                       RegistroOk = TblCons("Registro")
                    Else
                       RegistroOk = ""
                    End If
                End If
                Set TblCons = Nothing
                If ExisteUk <> "" Or ExisteOk <> "" Then
                   Print #1, Tab(150); " Registro:"; RegistroOk + " " + RegistroUk; " <<<<--JA EXISTIA : " + ExisteUk + " " + ExisteOk;
                End If
                Print #1,
            End If
        Wend
        Close #50
    End If
1000
    '****************************************************************************************************************************
    'Excluindo Duplos
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Documento,Banco,Agencia,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CobDoc" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Especie = " + MSqlStr("CH") + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Emissao = " + MSqlDat(TxtDataBase) + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Documento , Banco, Agencia, Conta" + Chr(13)
    SQL = SQL + " HAVING  COUNT(*) > 1"
    SQL = SQL + " )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        Set TblCons = Nothing
        SQL = " DELETE CobDoc" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " ROWID IN (" + Chr(13)
        SQL = SQL + "           SELECT RWID FROM" + Chr(13)
        SQL = SQL + "                          (" + Chr(13)
        SQL = SQL + "                           SELECT MAX(ROWID) AS RWID,Documento,Banco,Agencia,Conta" + Chr(13)
        SQL = SQL + "                           FROM" + Chr(13)
        SQL = SQL + "                           CobDoc" + Chr(13)
        SQL = SQL + "                           WHERE" + Chr(13)
        SQL = SQL + "                           (Documento,Banco,Agencia,Conta)" + Chr(13)
        SQL = SQL + "                           IN(" + Chr(13)
        SQL = SQL + "                              SELECT Documento,Banco,Agencia,Conta" + Chr(13)
        SQL = SQL + "                              FROM" + Chr(13)
        SQL = SQL + "                              CobDoc" + Chr(13)
        SQL = SQL + "                              WHERE" + Chr(13)
        SQL = SQL + "                              Especie = " + MSqlStr("CH") + Chr(13)
        SQL = SQL + "                              AND" + Chr(13)
        SQL = SQL + "                              Emissao = " + MSqlDat(TxtDataBase) + Chr(13)
        SQL = SQL + "                              GROUP BY" + Chr(13)
        SQL = SQL + "                              Documento , Banco, Agencia,Conta" + Chr(13)
        SQL = SQL + "                              HAVING  COUNT(*) > 1" + Chr(13)
        SQL = SQL + "                              )" + Chr(13)
        SQL = SQL + "                            GROUP BY" + Chr(13)
        SQL = SQL + "                            Documento , Banco, Agencia,Conta" + Chr(13)
        SQL = SQL + "                          )" + Chr(13)
        SQL = SQL + "          )"
        AbreTabela.SqlSELECT (SQL)
        GoTo 1000
    End If
    Set TblCons = Nothing
10000
    '****************************************************************************************************************************
    'Finalizador
    '****************************************************************************************************************************
    'For A = 1 To FinalizadorQtd
    'SQL = "SELECT * FROM CobFinalizador WHERE Codigo =" + msqlstr( Finalizador(A) + AspTip
    'Set TblCons = AbreTabela.SqlSelect(SQL)
    'If TblCons.EOF Then
    'SQL = "INSERT INTO CobFinalizador(" + Chr(13)
    'SQL = SQL + "Codigo , " + Chr(13)
    'SQL = SQL + "Nome ) " + Chr(13)
    'SQL = SQL + "VALUES( " + Chr(13)
    'SQL = SQL + msqlstr( Finalizador(A) + AspTip + " , " + Chr(13)
    'SQL = SQL + msqlstr( "NÃO DEFINIDO" + AspTip + " ) "
    'AbreTabela.SqlSELECT (SQL)
    'End If
    'Set TblCons = Nothing
    '****************************************************************************************************************************
    'If FinalizadorTot(A) > 0 Then
    'SQL = "SELECT * FROM CobFinalizadorMov "
    'SQL = SQL + " WHERE "
    'SQL = SQL + " Codigo = " + msqlstr( Finalizador(A) + AspTip
    'SQL = SQL + " AND "
    'SQL = SQL + " Loja = " + msqlstr( Loja + AspTip
    'SQL = SQL + " AND "
    'SQL = SQL + " Data = " + MascRetSql
    'Set TblCons = AbreTabela.SqlSelect(SQL)
    'If (TblCons.EOF) Then
    'SQL = "INSERT INTO CobFinalizadorMov(" + Chr(13)
    'SQL = SQL + "Codigo , " + Chr(13)
    'SQL = SQL + "Loja , " + Chr(13)
    'SQL = SQL + "Data , " + Chr(13)
    'SQL = SQL + "Valor ) " + Chr(13)
    'SQL = SQL + "VALUES( " + Chr(13)
    'SQL = SQL + msqlstr( Finalizador(A) + AspTip + " , " + Chr(13)
    'SQL = SQL + msqlstr( Loja + AspTip + " , " + Chr(13)
    'SQL = SQL + MascRetSql + " , " + Chr(13)
    'SQL = SQL + msqlstr( MascRet + AspTip + " ) "
    'AbreTabela.SqlSELECT (SQL)
    'Else
    'If FinalizadorTot(A) > TblCons("Valor") Then
    'SQL = " UPDATE CobFinalizadorMov SET"
    'SQL = SQL + " Valor = " + msqlstr( MascRet + AspTip
    'SQL = SQL + " WHERE "
    'SQL = SQL + " Codigo = " + AspTip + Finalizador(A) + AspTip
    'SQL = SQL + " AND "
    'SQL = SQL + " Loja = " + msqlstr( Loja + AspTip
    'SQL = SQL + " AND "
    'SQL = SQL + " Data = " + MascRetSql
    'AbreTabela.SqlSELECT (SQL)
    'End If
    'End If
    'Set TblCons = Nothing
    'End If
    'Next A
    Screen.MousePointer = 0
    Termometro.Visible = False
    Close
    VerificarTxt
    Exit Sub
Erros:
    If Err.Number = 53 Then Resume 1000
    Screen.MousePointer = 0
    Obs = "Erro Número : " + CStr(Err.Number) + Chr(13) + "Descrição: " + Err.Description
    MsgBox "Verifique a linha " + CStr(ContLinha) + " causadora do erro no arquivo " + Arq + Chr(13) + Obs, vbCritical, "Atenção!"
    Close
    Unload Me
Sair:
    Arquivo.RollbackTrans
    FrmCccOpeImportar.Caption = "Importação dos Movimentos"
    MsgBox "Não foi possível completar a operação!", vbExclamation
    Screen.MousePointer = 0
    Close
    Unload Me
End Sub


Private Sub VerificarTxt()
    Arq = "C:\Linner\Cht.Log"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub TxtLoja_GotFocus()
    If TxtLoja = "" Then TxtLoja = TblWorkEmp("Empresa")
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    MascTip = "##": MascCpo = TxtLoja: Mascara: TxtLoja = MascRet
    If Val(TxtLoja) = 0 Then End
End Sub
Private Sub TxtDataBase_GotFocus()
    If (TxtDataBase = "" Or Val(TxtDataBase) = 0) Then
        TxtDataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    TxtDataBase.SelStart = 0
    TxtDataBase.SelLength = Len(TxtDataBase)
    TxtDataBase.BackColor = &H80000016
End Sub
Private Sub TxtDatabase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataBase_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBase_LostFocus()
    TxtDataBase.BackColor = &H80000005
    If Len(TxtDataBase) <> 0 Then
        Set Foco = Me.TxtDataBase
        MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara: TxtDataBase = MascRet
        CmdImpOK.SetFocus
    End If
End Sub
Private Sub CmdImpOK_Click()
    Importar
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
