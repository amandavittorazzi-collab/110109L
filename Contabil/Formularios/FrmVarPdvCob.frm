VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarPdvCob 
   Caption         =   "Importação PDV para o Cobrança"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVarPdvCob.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   -30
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
      Begin VB.TextBox TxtArqCam 
         Height          =   315
         Left            =   300
         TabIndex        =   7
         Top             =   3315
         Width           =   6400
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   800
         Left            =   6100
         Picture         =   "FrmVarPdvCob.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5300
         Width           =   4500
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   800
         Left            =   700
         Picture         =   "FrmVarPdvCob.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   5300
         Width           =   4500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1485
         Left            =   300
         TabIndex        =   1
         Top             =   270
         Width           =   6400
         _Version        =   65536
         _ExtentX        =   11289
         _ExtentY        =   2619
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
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   1
            Left            =   2400
            TabIndex        =   4
            Top             =   850
            Width           =   1850
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "GZ Sistemas"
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
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   2
            Left            =   4300
            TabIndex        =   5
            Top             =   850
            Width           =   1850
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Simus - e_conect"
            ForeColor       =   8388736
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   0
            Left            =   300
            TabIndex        =   3
            Top             =   850
            Width           =   1850
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Simus - BR 500"
            ForeColor       =   255
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Este programa gera os arquivos do PDV para o Sistema de Cobrança"
            Height          =   210
            Left            =   210
            TabIndex        =   2
            Top             =   300
            Width           =   6000
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   300
         Top             =   4440
         Visible         =   0   'False
         Width           =   6400
         _ExtentX        =   11298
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
         Picture         =   "FrmVarPdvCob.frx":0E1E
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblLinha 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   300
         TabIndex        =   11
         Top             =   4800
         Visible         =   0   'False
         Width           =   6400
      End
      Begin VB.Label LblNome 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7400
         TabIndex        =   10
         Top             =   4500
         Visible         =   0   'False
         Width           =   3075
      End
      Begin VB.Label LblArqProd 
         AutoSize        =   -1  'True
         Caption         =   "Caminho dos  Arquivos de Pdv :"
         Height          =   210
         Left            =   300
         TabIndex        =   6
         Top             =   3120
         Width           =   2625
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3180
         Left            =   7400
         Picture         =   "FrmVarPdvCob.frx":0E3A
         Stretch         =   -1  'True
         Top             =   1100
         Width           =   3030
      End
   End
End
Attribute VB_Name = "FrmVarPdvCob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim AA
Dim Wz As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtArqCam = UCase("F:\")
    On Error GoTo 1000
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqCam = UCase(WW)
    Line Input #1, WW
    OptMarca(0).Value = True
1000
    Close 1
End Sub
Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    If Index = 0 Then TxtArqCam = "3": LblArqProd = "&Finalizadora:": TxtArqCam.Width = 1500: TxtArqCam.ToolTipText = "Separar por vírgula para mais de um finalizador": Exit Sub
    If Index = 1 Then TxtArqCam = "F:\FINALDIA\": LblArqProd = "&Caminho dos  Arquivos de Pdv :": TxtArqCam.Width = 5000: TxtArqCam.ToolTipText = ""
    If Index = 1 Then
        LblArqProd.Visible = True
        TxtArqCam.Visible = True
    Else
        LblArqProd.Visible = False
        TxtArqCam.Visible = False
    End If
End Sub
Private Sub TxtArqCam_GotFocus()
    TxtArqCam.SelStart = 0
    TxtArqCam.SelLength = Len(TxtArqCam)
    TxtArqCam.BackColor = &H80000016
End Sub
Private Sub TxtArqCam_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqCam_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqCam_LostFocus()
    TxtArqCam.BackColor = &H80000005
    If Right(TxtArqCam, 1) <> "\" And OptMarca(0) = False Then TxtArqCam.SetFocus
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqCam
    Close 1
End Sub
Private Sub CmdImpOK_Click()
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    If OptMarca(0).Value = True Then ImportarBr500: Unload Me: Exit Sub
    If OptMarca(1).Value = True Then ImportarGz: Unload Me: Exit Sub
    If OptMarca(2).Value = True Then ImportarEConect: Unload Me: Exit Sub
End Sub
Private Sub ImportarGz()
    Arq = TxtArqCam + "MOVOUTRA.TXT"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then
        MsgBox "Não Existe o Arquivo : " + Arq, vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Open "C:\Linner\Cheques.Log" For Output As #2
    Print #2, "LOG DE OCORRÊNCIAS ..."
    Print #2,
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(Arq)
    Termometro.Visible = True
    LblNome.Visible = True
    LblLinha.Visible = True
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    Linha = 0
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        Linha = Linha + 1
        LblLinha.Caption = Trim(MFormat(Linha, "######") + " " + Left(Wz, 100))
        DoEvents
        Termometro.Value = Termometro.Value + Len(Wz)
        If Mid(Wz, 16, 2) = "03" And (Mid$(Wz, 118, 3) = "002" Or Mid$(Wz, 118, 3) = "003") Then
            ChequeCnpjCpf = MFormat(Mid(Wz, 121, 19), "{##############}")
            If Val(ChequeCnpjCpf) <> 0 Then
                ChequeCpfResponsavel = MFormat(Mid(Wz, 121, 19), "{##############}")
                ChequeBanco = MFormat(Mid(Wz, 140, 3), "{###}")
                ChequeNumero = MFormat(Mid(Wz, 159, 6), "{######}")
                ChequeAgencia = MFormat(Mid(Wz, 143, 7), "{#######}")
                ChequeEmissao = Mid(Wz, 111, 2) + "/" + Mid(Wz, 109, 2) + "/" + Mid(Wz, 105, 4)
                ChequeVencimento = Mid(Wz, 171, 2) + "/" + Mid(Wz, 169, 2) + "/" + Mid(Wz, 165, 4)
                ChequeConta = MFormat(Mid(Wz, 217, 10), "{##########}")
                ChequeValor = MFormat(MVal(Mid(Wz, 59, 12)) / 100, "9999999#.##")
                ChequeFiscal = Mid(Wz, 468, 4)
                ChequeCheckout = Mid(Wz, 99, 2)
                Serasa = ""
                '****************************************************************************************************************
                'TESTA BANCO
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CobBanco WHERE Codigo = " + MSqlStr(ChequeBanco)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Print #2, " Linha : " + MFormat(Linha, "######") + " BANCO FEBRABAN NÃO CADASTRADO : " + ChequeBanco + " <<<<--NÃO INCLUIDO"
                    Set TblCons = Nothing
                    GoTo 1000
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                'TESTA CGCCPF
                '****************************************************************************************************************
                SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + MSqlStr(ChequeCnpjCpf)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    ClienteCartao = PSqlRegSeq("CadCliente")
                    ClienteCartaoResponsavel = ClienteCartao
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
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA") + " ," + Chr(13)
                    SQL = SQL + MSqlStr(Loja) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA PELO CHECKOUT") + " ," + Chr(13)
                    SQL = SQL + MSqlDat(DataBase) + " ," + Chr(13)
                    SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    Nome = "INCLUIDO DIRETAMENTE PELO SISTEMA"
                    NomeResp = Nome
                Else
                    ClienteCartao = TblCons("Cartao")
                    ClienteCartaoResponsavel = ClienteCartao
                    Nome = TblCons("Nome")
                    NomeResp = Nome
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = "SELECT Registro FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE Documento = " + MSqlStr(ChequeNumero) + Chr(13)
                SQL = SQL + " AND Banco =" + MSqlStr(ChequeBanco) + Chr(13)
                SQL = SQL + " AND Agencia =" + MSqlStr(ChequeAgencia) + Chr(13)
                SQL = SQL + " AND Conta =" + MSqlStr(ChequeConta) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ChNum = ChNum + 1
                MascTip = "###": MascCpo = ChNum: Mascara: ChNum = MascRet
                Print #2, " Linha:" + MFormat(Linha, "######"); " ";
                Print #2, " Numero:"; ChNum; " ";
                Print #2, " Esp:CH ";
                Print #2, " Doc:"; ChequeNumero; " ";
                Print #2, " Bco:"; ChequeBanco; " ";
                Print #2, " Age:"; ChequeAgencia; " ";
                Print #2, " Cta:"; ChequeConta; " ";
                Print #2, " Emis:"; TxtDataBase; " ";
                Print #2, " Vlr:"; ChequeValor; " ";
                '****************************************************************************************************************
                If TblCons.EOF Then
                    '************************************************************************************************************
                    Registro = PSqlRegSeq("CobDoc")
                    '************************************************************************************************************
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
                    SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                     'Registro
                    SQL = SQL + MSqlDat(DataBase) + ", " + Chr(13)                     'Entrada
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Lote
                    SQL = SQL + MSqlStr(Loja) + ", " + Chr(13)                         'Loja
                    SQL = SQL + MSqlStr(ChequeCheckout) + ", " + Chr(13)               'Checkout
                    SQL = SQL + MSqlStr(ChequeNumero) + ", " + Chr(13)                 'Documento
                    SQL = SQL + MSqlStr("CH") + ", " + Chr(13)                         'Especie
                    SQL = SQL + MSqlStr(ChequeBanco) + ", " + Chr(13)                  'Banco
                    SQL = SQL + MSqlStr(ChequeAgencia) + ", " + Chr(13)                'Agencia
                    SQL = SQL + MSqlStr(ChequeConta) + ", " + Chr(13)                  'Conta
                    SQL = SQL + MSqlStr(Left(Nome, 30)) + ", " + Chr(13)               'Nome
                    SQL = SQL + MSqlStr(Left(NomeResp, 30)) + ", " + Chr(13)           'Observacao
                    SQL = SQL + MSqlDat(ChequeEmissao) + ", " + Chr(13)                'Emissao
                    SQL = SQL + MSqlDat(ChequeVencimento) + ", " + Chr(13)             'Vencimento
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Pagamento
                    SQL = SQL + MSqlNum(ChequeValor) + ", " + Chr(13)                  'Valor
                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                         'Cobrador
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Alinea
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Transmitido
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Efetivado
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Financeiro
                    SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + ", " + Chr(13)   'Alterado
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + ", " + Chr(13)                'CnpjCpfCheque
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)                'Cartao
                    SQL = SQL + MSqlStr(ChequeCpfResponsavel) + ", " + Chr(13)         'CnpjCpfResponsavel
                    SQL = SQL + MSqlStr(ClienteCartaoResponsavel) + ") " + Chr(13)     'CartaoResponsavel
                    AbreTabela.SqlSELECT (SQL)
                    Print #2, " Reg:"; Registro; " <<<<--INCLUIDO  "
                Else
                    Print #2, " Reg:"; TblCons("Registro"); " <<<<--JA EXISTIA "
                End If
                '****************************************************************************************************************
                LblNome = Trim(ClienteCartao + "-" + Nome)
                DoEvents
                '****************************************************************************************************************
            End If
1000
        End If
    Wend
    Close
    '****************************************************************************************************************************
    LblNome = "Aguarde..."
    DoEvents
    '****************************************************************************************************************************
    'Excluindo Duplos
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Documento,Banco,Agencia,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CobDoc" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Especie = 'CH'" + Chr(13)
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
        SQL = SQL + "                              Especie = 'CH'" + Chr(13)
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
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    LblNome.Visible = False
    LblLinha.Visible = False
    '****************************************************************************************************************************
    LblNome = ""
    LblLinha = ""
    '****************************************************************************************************************************
    Close
    Arq = "C:\Linner\Cheques.Log"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub ImportarBr500()
    Arq = "F:\SOCIR32\EXPORTAD\MOV0A115.MOV"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then
        MsgBox "Não Existe o Arquivo : " + Arq, vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Open "C:\Linner\Cheques.Log" For Output As #2
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(Arq)
    Termometro.Visible = True
    LblNome.Visible = True
    LblLinha.Visible = True
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    Linha = 0
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        Linha = Linha + 1
        LblLinha.Caption = Trim(MFormat(Linha, "######") + " " + Left(Wz, 100))
        DoEvents
        Termometro.Value = Termometro.Value + Len(Wz)
        If InStr(Mid(Wz, 25, 1), Trim(TxtArqCam)) <> 0 Then
            ChequeCnpjCpf = MFormat(Mid(Wz, 100, 15), "{##############}")
            If Val(ChequeCnpjCpf) <> 0 Then
                ChequeCpfResponsavel = MFormat(Mid(Wz, 100, 15), "{##############}")
                ChequeBanco = MFormat(Mid(Wz, 75, 3), "{###}")
                ChequeNumero = MFormat(Mid(Wz, 63, 6), "{######}")
                ChequeAgencia = MFormat(Mid(Wz, 69, 4), "{#######}")
                ChequeEmissao = Mid(Wz, 7, 2) + "/" + Mid(Wz, 5, 2) + "/" + Mid(Wz, 1, 4)
                ChequeVencimento = Mid(Wz, 84, 2) + "/" + Mid(Wz, 82, 2) + "/" + Mid(Wz, 78, 4)
                ChequeConta = MFormat(Mid(Wz, 49, 10), "{##########}")
                ChequeValor = MFormat(MVal(Mid(Wz, 27, 12)) / 100, "9999999#.##")
                ChequeFiscal = "0000"
                ChequeCheckout = Mid(Wz, 10, 2)
                Serasa = ""
                '****************************************************************************************************************
                'TESTA BANCO
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CobBanco WHERE Codigo = " + MSqlStr(ChequeBanco)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Print #2, " Linha : " + MFormat(Linha, "######") + " BANCO FEBRABAN NÃO CADASTRADO : " + ChequeBanco + " <<<<--NÃO INCLUIDO"
                    Set TblCons = Nothing
                    GoTo 1000
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                'TESTA CGCCPF
                '****************************************************************************************************************
                SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + MSqlStr(ChequeCnpjCpf)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    ClienteCartao = PSqlRegSeq("CadCliente")
                    ClienteCartaoResponsavel = ClienteCartao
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
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA") + " ," + Chr(13)
                    SQL = SQL + MSqlStr(Loja) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA PELO CHECKOUT") + " ," + Chr(13)
                    SQL = SQL + MSqlDat(DataBase) + " ," + Chr(13)
                    SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    Nome = "INCLUIDO DIRETAMENTE PELO SISTEMA"
                    NomeResp = Nome
                Else
                    ClienteCartao = TblCons("Cartao")
                    ClienteCartaoResponsavel = ClienteCartao
                    Nome = TblCons("Nome")
                    NomeResp = Nome
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = "SELECT Registro FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE Documento = " + MSqlStr(ChequeNumero) + Chr(13)
                SQL = SQL + " AND Banco =" + MSqlStr(ChequeBanco) + Chr(13)
                SQL = SQL + " AND Agencia =" + MSqlStr(ChequeAgencia) + Chr(13)
                SQL = SQL + " AND Conta =" + MSqlStr(ChequeConta) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ChNum = ChNum + 1
                MascTip = "###": MascCpo = ChNum: Mascara: ChNum = MascRet
                Print #2, " Linha:" + MFormat(Linha, "######"); " ";
                Print #2, " Numero:"; ChNum; " ";
                Print #2, " Esp:CH ";
                Print #2, " Doc:"; ChequeNumero; " ";
                Print #2, " Bco:"; ChequeBanco; " ";
                Print #2, " Age:"; ChequeAgencia; " ";
                Print #2, " Cta:"; ChequeConta; " ";
                Print #2, " Emis:"; TxtDataBase; " ";
                Print #2, " Vlr:"; ChequeValor; " ";
                '****************************************************************************************************************
                If TblCons.EOF Then
                    '************************************************************************************************************
                    Registro = PSqlRegSeq("CobDoc")
                    '************************************************************************************************************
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
                    SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                     'Registro
                    SQL = SQL + MSqlDat(DataBase) + ", " + Chr(13)                     'Entrada
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Lote
                    SQL = SQL + MSqlStr(Loja) + ", " + Chr(13)                         'Loja
                    SQL = SQL + MSqlStr(ChequeCheckout) + ", " + Chr(13)               'Checkout
                    SQL = SQL + MSqlStr(ChequeNumero) + ", " + Chr(13)                 'Documento
                    SQL = SQL + MSqlStr("CH") + ", " + Chr(13)                         'Especie
                    SQL = SQL + MSqlStr(ChequeBanco) + ", " + Chr(13)                  'Banco
                    SQL = SQL + MSqlStr(ChequeAgencia) + ", " + Chr(13)                'Agencia
                    SQL = SQL + MSqlStr(ChequeConta) + ", " + Chr(13)                  'Conta
                    SQL = SQL + MSqlStr(Left(Nome, 30)) + ", " + Chr(13)               'Nome
                    SQL = SQL + MSqlStr(Left(NomeResp, 30)) + ", " + Chr(13)           'Observacao
                    SQL = SQL + MSqlDat(ChequeEmissao) + ", " + Chr(13)                'Emissao
                    SQL = SQL + MSqlDat(ChequeVencimento) + ", " + Chr(13)             'Vencimento
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Pagamento
                    SQL = SQL + MSqlNum(ChequeValor) + ", " + Chr(13)                  'Valor
                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                         'Cobrador
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Alinea
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Transmitido
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Efetivado
                    SQL = SQL + "Null" + ", " + Chr(13)                                'Financeiro
                    SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + ", " + Chr(13)   'Alterado
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + ", " + Chr(13)                'CnpjCpfCheque
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)                'Cartao
                    SQL = SQL + MSqlStr(ChequeCpfResponsavel) + ", " + Chr(13)         'CnpjCpfResponsavel
                    SQL = SQL + MSqlStr(ClienteCartaoResponsavel) + ") " + Chr(13)     'CartaoResponsavel
                    AbreTabela.SqlSELECT (SQL)
                    Print #2, " Reg:"; Registro; " <<<<--INCLUIDO  "
                Else
                    Print #2, " Reg:"; TblCons("Registro"); " <<<<--JA EXISTIA "
                End If
                '****************************************************************************************************************
                LblNome = Trim(ClienteCartao + "-" + Nome)
                DoEvents
                '****************************************************************************************************************
            End If
1000
        End If
    Wend
    Close
    '****************************************************************************************************************************
    LblNome = "Aguarde..."
    DoEvents
    '****************************************************************************************************************************
    'Excluindo Duplos
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Documento,Banco,Agencia,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CobDoc" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Especie = 'CH'" + Chr(13)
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
        SQL = SQL + "                              Especie = 'CH'" + Chr(13)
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
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    LblNome.Visible = False
    LblLinha.Visible = False
    '****************************************************************************************************************************
    LblNome = ""
    LblLinha = ""
    '****************************************************************************************************************************
    Close
    Arq = "C:\Linner\Cheques.Log"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub ImportarEConect()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Open "C:\Linner\Cheques.Log" For Output As #2
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    SQL = " SELECT * FROM TB_BDC_MOVI_FINALIZADORA" + Chr(13)
    SQL = SQL + " WHERE CODIGO_FINALIZADORA IN (2,3)" + Chr(13)
    SQL = SQL + " AND   DATA_MOVIMENTO = " + MSqlDat(DataBase) + Chr(13)
    SQL = SQL + " AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("EMPRESA")) + Chr(13)
    SQL = SQL + " AND   NUMERO_CUPOM IN (SELECT NUMERO_CUPOM FROM TB_BDC_CAPA_CUPOM" + Chr(13)
    SQL = SQL + "                        WHERE SITUACAO_CAPA = 7" + Chr(13)
    SQL = SQL + "                        AND   DATA_MOVIMENTO = " + MSqlDat(DataBase) + Chr(13)
    SQL = SQL + "                        AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("EMPRESA")) + Chr(13)
    SQL = SQL + "                        )" + Chr(13)
    SQL = SQL + " ORDER BY NUMERO_CUPOM"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    LblNome.Visible = True
    LblLinha.Visible = True
    '****************************************************************************************************************************
    Set TblConsMov = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsMov.EOF) Then
        TblConsMov.MoveFirst
        While Not (TblConsMov.EOF)
            LblLinha.Caption = PFormat(TblConsMov("NUMERO_CUPOM"), "#######")
            DoEvents
            Termometro.Value = Termometro.Value + 1: DoEvents
            ChequeCnpjCpf = PFormat(TblConsMov("NUMERO_CPF_CNPJ"), "{##############}")
            If Val(ChequeCnpjCpf) <> 0 Then
                ChequeCpfResponsavel = PFormat(TblConsMov("NUMERO_CPF_CNPJ"), "{##############}")
                ChequeBanco = PFormat(TblConsMov("CODIGO_BANCO"), "{###}")
                ChequeNumero = PFormat(TblConsMov("NUMERO_CHEQUE"), "{######}")
                ChequeAgencia = PFormat(TblConsMov("CODIGO_AGENCIA"), "{#######}")
                ChequeEmissao = Format(TblConsMov("DATA_MOVIMENTO"), "DD/MM/YYYY")
                If IsNull(TblConsMov("DATA_DEPOSITO")) Then
                   ChequeVencimento = Format(TblConsMov("DATA_MOVIMENTO"), "DD/MM/YYYY")
                Else
                   ChequeVencimento = Format(TblConsMov("DATA_DEPOSITO"), "DD/MM/YYYY")
                End If
                ChequeConta = PFormat(TblConsMov("NUMERO_CONTA"), "{##########}")
                ChequeValor = PFormat(TblConsMov("VALOR") + TblConsMov("VALOR_JUROS"), "9999999#.##")
                ChequeFiscal = PFormat(TblConsMov("USUARIO_AUTORIZOU"), "{####}")
                ChequeCheckout = PFormat(TblConsMov("NUMERO_PDV"), "{##}")
                Serasa = ""
                '****************************************************************************************************************
                'TESTA CGCCPF
                '****************************************************************************************************************
                SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + MSqlStr(ChequeCnpjCpf)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    ClienteCartao = PSqlRegSeq("CadCliente")
                    ClienteCartaoResponsavel = ClienteCartao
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
                    SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)
                    SQL = SQL + MSqlStr(ChequeCnpjCpf) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA") + " ," + Chr(13)
                    SQL = SQL + MSqlStr(Loja) + " ," + Chr(13)
                    SQL = SQL + MSqlStr("00") + " ," + Chr(13)
                    SQL = SQL + MSqlStr("INCLUIDO DIRETAMENTE PELO SISTEMA PELO CHECKOUT") + " ," + Chr(13)
                    SQL = SQL + MSqlDat(DataBase) + " ," + Chr(13)
                    SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    Nome = "INCLUIDO DIRETAMENTE PELO SISTEMA"
                    NomeResp = Nome
                Else
                    ClienteCartao = TblCons("Cartao")
                    ClienteCartaoResponsavel = ClienteCartao
                    Nome = TblCons("Nome")
                    NomeResp = Nome
                End If
                Set TblCons = Nothing
                NomeResp = Left(NomeResp, 25) + " " + ChequeFiscal
                '****************************************************************************************************************
                SQL = "SELECT Registro FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE Documento = " + MSqlStr(ChequeNumero) + Chr(13)
                SQL = SQL + " AND Banco =" + MSqlStr(ChequeBanco) + Chr(13)
                SQL = SQL + " AND Agencia =" + MSqlStr(ChequeAgencia) + Chr(13)
                SQL = SQL + " AND Conta =" + MSqlStr(ChequeConta) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ChNum = ChNum + 1
                MascTip = "###": MascCpo = ChNum: Mascara: ChNum = MascRet
                Print #2, " Cupom:" + LblLinha.Caption; " ";
                Print #2, " Numero:"; ChNum; " ";
                Print #2, " Esp:CH ";
                Print #2, " Doc:"; ChequeNumero; " ";
                Print #2, " Bco:"; ChequeBanco; " ";
                Print #2, " Age:"; ChequeAgencia; " ";
                Print #2, " Cta:"; ChequeConta; " ";
                Print #2, " Emis:"; DataBase; " ";
                Print #2, " Vlr:"; ChequeValor; " ";
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CobBanco" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(ChequeBanco)
                Set TblConsBco = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If TblConsBco.EOF Then
                    Print #2, "                <<<<--BANCO NÃO CADASTRADO"
                Else
                    If TblCons.EOF And Not (TblConsBco.EOF) Then
                        '************************************************************************************************************
                        Registro = PSqlRegSeq("CobDoc")
                        '************************************************************************************************************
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
                        SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                     'Registro
                        SQL = SQL + MSqlDat(DataBase) + ", " + Chr(13)                     'Entrada
                        SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Lote
                        SQL = SQL + MSqlStr(Loja) + ", " + Chr(13)                         'Loja
                        SQL = SQL + MSqlStr(ChequeCheckout) + ", " + Chr(13)               'Checkout
                        SQL = SQL + MSqlStr(ChequeNumero) + ", " + Chr(13)                 'Documento
                        SQL = SQL + MSqlStr("CH") + ", " + Chr(13)                         'Especie
                        SQL = SQL + MSqlStr(ChequeBanco) + ", " + Chr(13)                  'Banco
                        SQL = SQL + MSqlStr(ChequeAgencia) + ", " + Chr(13)                'Agencia
                        SQL = SQL + MSqlStr(ChequeConta) + ", " + Chr(13)                  'Conta
                        SQL = SQL + MSqlStr(Left(Nome, 30)) + ", " + Chr(13)               'Nome
                        SQL = SQL + MSqlStr(Left(NomeResp, 30)) + ", " + Chr(13)           'Observacao
                        SQL = SQL + MSqlDat(ChequeEmissao) + ", " + Chr(13)                'Emissao
                        SQL = SQL + MSqlDat(ChequeVencimento) + ", " + Chr(13)             'Vencimento
                        SQL = SQL + "Null" + ", " + Chr(13)                                'Pagamento
                        SQL = SQL + MSqlNum(ChequeValor) + ", " + Chr(13)                  'Valor
                        SQL = SQL + MSqlStr("99") + ", " + Chr(13)                         'Cobrador
                        SQL = SQL + MSqlStr("00") + ", " + Chr(13)                         'Alinea
                        SQL = SQL + "Null" + ", " + Chr(13)                                'Transmitido
                        SQL = SQL + "Null" + ", " + Chr(13)                                'Efetivado
                        SQL = SQL + "Null" + ", " + Chr(13)                                'Financeiro
                        SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + ", " + Chr(13)   'Alterado
                        SQL = SQL + MSqlStr(ChequeCnpjCpf) + ", " + Chr(13)                'CnpjCpfCheque
                        SQL = SQL + MSqlStr(ClienteCartao) + " ," + Chr(13)                'Cartao
                        SQL = SQL + MSqlStr(ChequeCpfResponsavel) + ", " + Chr(13)         'CnpjCpfResponsavel
                        SQL = SQL + MSqlStr(ClienteCartaoResponsavel) + ") " + Chr(13)     'CartaoResponsavel
                        AbreTabela.SqlSELECT (SQL)
                        Print #2, " Reg:"; Registro; " <<<<--INCLUIDO  "
                    Else
                        Print #2, " Reg:"; TblCons("Registro"); " <<<<--JA EXISTIA "
                    End If
                End If
                '****************************************************************************************************************
                LblNome = Trim(ClienteCartao + "-" + Nome)
                DoEvents
                '****************************************************************************************************************
                Set TblConsBco = Nothing
            Else
                 Print #2, " Cupom:" + LblLinha.Caption; "---------------------------------------------------->>>>>>>>>>>>>>-->>>>>>->>> NÃO CARREGADO POIS O CNPJCPF ESTA ZERADO  <<<<--NÃO INCLUIDO "
            End If
            TblConsMov.MoveNext
        Wend
    End If
    Close
    '****************************************************************************************************************************
    LblNome = "Aguarde..."
    DoEvents
    '****************************************************************************************************************************
    'Excluindo Duplos
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " SELECT Documento,Banco,Agencia,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CobDoc" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Especie = 'CH'" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Emissao = " + MSqlDat(DataBase) + Chr(13)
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
        SQL = SQL + "                              Especie = 'CH'" + Chr(13)
        SQL = SQL + "                              AND" + Chr(13)
        SQL = SQL + "                              Emissao = " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + "                              GROUP BY" + Chr(13)
        SQL = SQL + "                              Documento , Banco, Agencia,Conta" + Chr(13)
        SQL = SQL + "                              HAVING  COUNT(*) > 1" + Chr(13)
        SQL = SQL + "                              )" + Chr(13)
        SQL = SQL + "                            GROUP BY" + Chr(13)
        SQL = SQL + "                            Documento , Banco, Agencia,Conta" + Chr(13)
        SQL = SQL + "                          )" + Chr(13)
        SQL = SQL + "          )"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    LblNome.Visible = False
    LblLinha.Visible = False
    '****************************************************************************************************************************
    LblNome = ""
    LblLinha = ""
    '****************************************************************************************************************************
    Close
    Arq = "C:\Linner\Cheques.Log"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
