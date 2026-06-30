VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContImportacaoApuCC 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Fechamento Mensal - Apuração de Resultado (C.Custo)"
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
   Icon            =   "FrmContImportacaoApuCC.frx":0000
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
      Begin VB.Frame Frame1 
         ForeColor       =   &H000000C0&
         Height          =   885
         Left            =   180
         TabIndex        =   2
         Top             =   3960
         Width           =   11115
         Begin MSComctlLib.ProgressBar Termometro 
            Height          =   255
            Left            =   30
            TabIndex        =   4
            Top             =   550
            Width           =   10965
            _ExtentX        =   19341
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "LOTE   :   999999"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   360
            Left            =   3900
            TabIndex        =   3
            Top             =   180
            Width           =   2565
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6500
         Picture         =   "FrmContImportacaoApuCC.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Importar"
         Height          =   1000
         Left            =   800
         Picture         =   "FrmContImportacaoApuCC.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3495
         Left            =   180
         TabIndex        =   1
         Top             =   240
         Width           =   11040
         _Version        =   65536
         _ExtentX        =   19473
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
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2895
            Left            =   6720
            Picture         =   "FrmContImportacaoApuCC.frx":149E
            Stretch         =   -1  'True
            Top             =   360
            Width           =   3855
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            Caption         =   $"FrmContImportacaoApuCC.frx":10844
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   1275
            Left            =   750
            TabIndex        =   7
            Top             =   420
            Width           =   4815
         End
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Height          =   225
         Left            =   180
         TabIndex        =   8
         Top             =   3780
         Width           =   11085
      End
   End
End
Attribute VB_Name = "FrmContImportacaoApuCC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Debite As String
Dim Credite As String
Dim Valor As Double
Dim RegContabil As String
Private Sub Form_Load()
    ServerOk = "OK"
    AjusteAutomatico = False
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '**********************************************************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    '**********************************************************************************************
    LblMens = "Este Módulo Fará Automaticamente os Lançamentos de acordo com Saldo Atual "
    LblMens = LblMens + "das Contas conforme Cadastro de Conta Resultado referente ao mês " + CStr(Format(TblWorkEmp("Data"), "MM/YY")) + "."
    LblMens = MMsn(LblMens, 3)
    CmdOK.Enabled = True
    '**********************************************************************************************
    Termometro.Visible = False
    Me.Show
    '**********************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOK_Click()
    Dim CCusto(9999) As String
    Dim CCustoQtd As Integer
    Dim CCustoVlr(9999) As Double
    '************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
        '************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}" & Chr(13) & _
                   "Fechamento Mensal não Autorizado.", vbInformation, "Mensagem..."
            CmdOK.Enabled = False
            Set TblCons = Nothing
            Exit Sub
        End If
        '************************************************************************************************************************
    End If
    '**********************************************************************************************
    Sistema = "APURAÇÃO"
    AjusteAutomatico = True
    '**********************************************************************************************
    Screen.MousePointer = vbHourglass
    '**********************************************************************************************
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: DataLctoSql = MascRetSql
    '**********************************************************************************************
'    RegContabil = PFormat(MVal(PSqlMaxReg("ContLancamento", , True)) + 1, "##########")
    '**********************************************************************************************
    SQL = "UPDATE ContPlanoSaldoCC C" + Chr(13)
    SQL = SQL + " SET  Elementar = " + MSqlStr("E") + "," + Chr(13)
    SQL = SQL + "      Classificacao = (SELECT P.Classificacao" + Chr(13)
    SQL = SQL + "                       FROM ContPlano P" + Chr(13)
    SQL = SQL + "                       WHERE C.Redutor = P.Redutor " + Chr(13)
    SQL = SQL + "                       AND C.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + "                       AND C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + " WHERE EXISTS         (SELECT 1" + Chr(13)
    SQL = SQL + "                       FROM ContPlano P" + Chr(13)
    SQL = SQL + "                       WHERE C.Redutor = P.Redutor " + Chr(13)
    SQL = SQL + "                       AND C.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + "                       AND C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                      )" + Chr(13)
    SQL = SQL + " AND   Classificacao IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************
   SQL = "SELECT * FROM ContApuracao" + Chr(13)
   SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   Set TblConsApu = AbreTabela.SqlSELECT(SQL)
   If TblConsApu.EOF Then
        Set TblConsApu = Nothing
        Me.Hide
        MsgBox "FAVOR CADASTRAR OS GRUPOS DE CONTAS A QUE SERÃO DISTRIBUIDO" + Chr(13) + Chr(13) + "         E A CONTA DE LUCRO E/OU PREJUIZO DO EXERCÍCIO... ", vbExclamation, "Atenção ! ! !"
        Screen.MousePointer = 0
        FrmContApuracao.Show
        Unload Me
        Exit Sub
    End If
    TblConsApu.MoveFirst
    '*************************************************************************************
    Arquivo.BeginTrans
    '*************************************************************************************
    Partida = TblConsApu("Classificacao")
    '*************************************************************************************
    While Not (TblConsApu.EOF)
        SQL = " SELECT S.Redutor AS Redutor," + Chr(13)
        SQL = SQL + " S.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " S.CCusto AS CCusto," + Chr(13)
        SQL = SQL + " S.MesAno AS MesAno," + Chr(13)
        SQL = SQL + " S.SaldoInicial AS SaldoInicial," + Chr(13)
        SQL = SQL + " S.Debito AS Debito," + Chr(13)
        SQL = SQL + " S.Credito AS Credito," + Chr(13)
        SQL = SQL + " S.SaldoFinal AS SaldoFinal," + Chr(13)
        SQL = SQL + " S.Classificacao AS Classificacao," + Chr(13)
        SQL = SQL + " P.Descricao AS Descricao," + Chr(13)
        SQL = SQL + " S.Elementar AS Elementar" + Chr(13)
        SQL = SQL + " FROM ContPlano P,ContPlanoSaldoCC S" + Chr(13)
        SQL = SQL + " WHERE P.Redutor = S.Redutor" + Chr(13)
        SQL = SQL + " AND   P.Empresa = S.Empresa" + Chr(13)
        SQL = SQL + " AND   SUBSTR(S.Classificacao,1," + CStr(Len(Trim(TblConsApu("ContraPartida")))) + ") = " + AspTip + TblConsApu("ContraPartida") + AspTip + Chr(13)
        SQL = SQL + " AND   S.Elementar = " + MSqlStr("E") + Chr(13)
        SQL = SQL + " AND   S.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   S.MesAno = " + AspTip + Format(CDate(TblWorkEmp("Data")), "MMYY") + AspTip + Chr(13)
        SQL = SQL + " AND   S.SaldoFinal <> " + MSqlNum(0) + Chr(13)
        SQL = SQL + " ORDER BY S.Classificacao,S.CCusto"
        '********************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL) + 1
        Termometro.Value = 0
        '********************************************************************************************************************************
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdo.EOF) Then
            TblConsSdo.MoveFirst
            '****************************************************************************************************************************
            AcRedutor = TblConsSdo("Redutor")
            AcClassificacao = TblConsSdo("Classificacao") + TblConsSdo("CCusto")
            AcDescricao = TblConsSdo("Descricao")
            CCustoQtd = 0
            Valor = 0
            '****************************************************************************************************************************
            Historico = "APURAÇÃO DE RESULTADO (" + TblConsApu("ContraPartida") + " X " + Partida + " ) " + " C.Custo : " + TblConsSdo("CCusto")
            '****************************************************************************************************************************
            While Not (TblConsSdo.EOF)
                '************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '************************************************************************************************************************
                LblMsn = TblConsSdo("Classificacao") + " " + TblConsSdo("Descricao") + "   CCusto : " + TblConsSdo("Ccusto"): DoEvents
                '************************************************************************************************************************
                If AcClassificacao <> TblConsSdo("Classificacao") + TblConsSdo("CCusto") Then
                    If Valor < 0 Then
                       Deb = Right(TblConsApu("Classificacao"), 7)
                       Cre = Mid(AcClassificacao, 7, 7)
                    Else
                       Cre = Right(TblConsApu("Classificacao"), 7)
                       Deb = Mid(AcClassificacao, 7, 7)
                    End If
                    '********************************************************************************************************************
                    Debite = Deb
                    Credite = Cre
                    '********************************************************************************************************************
                    Lote = "999999"
                    Redutor = AcRedutor
                    Classificacao = Left(AcClassificacao, 13)
                    Descricao = Left(AcDescricao, 30)
                    '********************************************************************************************************************
                    GoSub Lancamento
                    '********************************************************************************************************************
                    For ALoop = 1 To CCustoQtd
                        CCusto(ALoop) = ""
                        CCustoVlr(ALoop) = 0
                    Next ALoop
                    '********************************************************************************************************************
                    CCustoQtd = 0
                    Valor = 0
                    '********************************************************************************************************************
                    AcRedutor = TblConsSdo("Redutor")
                    AcClassificacao = TblConsSdo("Classificacao") + TblConsSdo("CCusto")
                    AcDescricao = TblConsSdo("Descricao")
                    '********************************************************************************************************************
                    Historico = "APURAÇÃO DE RESULTADO (" + TblConsApu("ContraPartida") + " X " + Partida + " ) " + " C.Custo : " + TblConsSdo("CCusto")
                    '********************************************************************************************************************
                End If
                '************************************************************************************************************************
                CCustoQtd = CCustoQtd + 1
                CCusto(CCustoQtd) = TblConsSdo("CCusto")
                CCustoVlr(CCustoQtd) = Round(TblConsSdo("SaldoFinal"), 2)
                Valor = Valor + Round(TblConsSdo("SaldoFinal"), 2)
                '************************************************************************************************************************
                TblConsSdo.MoveNext
            Wend
        End If
        Set TblConsSdo = Nothing
        If Valor < 0 Then
           Deb = Right(TblConsApu("Classificacao"), 7)
           Cre = Mid(AcClassificacao, 7, 7)
        Else
           Cre = Right(TblConsApu("Classificacao"), 7)
           Deb = Mid(AcClassificacao, 7, 7)
        End If
        '********************************************************************************************************************
        Debite = Deb
        Credite = Cre
        '********************************************************************************************************************
        Lote = "999999"
        Redutor = AcRedutor
        Classificacao = Left(AcClassificacao, 13)
        Descricao = Left(AcDescricao, 30)
        '********************************************************************************************************************
        GoSub Lancamento
        '********************************************************************************************************************
        For ALoop = 1 To CCustoQtd
            CCusto(ALoop) = ""
            CCustoVlr(ALoop) = 0
        Next ALoop
        '********************************************************************************************************************
        CCustoQtd = 0
        Valor = 0
        '********************************************************************************************************************
        TblConsApu.MoveNext
    Wend
    '************************************************************************************************************************
    If Valor < 0 Then
       Deb = Right(Partida, 7)
       Cre = Mid(AcClassificacao, 7, 7)
    Else
       Cre = Right(Partida, 7)
       Deb = Mid(AcClassificacao, 7, 7)
    End If
    '********************************************************************************************************************
    Debite = Deb
    Credite = Cre
    '********************************************************************************************************************
    Lote = "999999"
    Redutor = AcRedutor
    Classificacao = Left(AcClassificacao, 13)
    Descricao = Left(AcDescricao, 30)
    '********************************************************************************************************************
    GoSub Lancamento
    '********************************************************************************************************************
    Set TblConsApu = Nothing
    '********************************************************************************************************************
    Arquivo.CommitTrans
    Termometro.Visible = False
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    Screen.MousePointer = 0
    If AjusteAutomaticoContabil = True Then FrmContAjuste.Show
    Unload Me
    Exit Sub
Lancamento:
    If Valor = 0 Then Return
    '****************************************************************************************************************************
    '********************************************* LANÇAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PSqlRegSeq("ContLancamento", TblWorkEmp("Empresa"), True) 'RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "Sigla ," + Chr(13)
    SQL = SQL + "Origem," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + MSqlStr("APU") + " ," + Chr(13)
    SQL = SQL + MSqlStr(Right(Historico, 2)) + " ," + Chr(13)
    SQL = SQL + MSqlStr("000") + " ," + Chr(13)
    SQL = SQL + DataLctoSql + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + MSqlStr(Historico) + " ," + Chr(13)
    SQL = SQL + MSqlNum(Abs(Valor)) + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("9") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* VINCULO***********************************************************************
    '****************************************************************************************************************************
    Sequencia = MFormat(1, "#####")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Empresa" + ", " + Chr(13)
    SQL = SQL + "Sequencia" + ", " + Chr(13)
    SQL = SQL + "Tipo" + ", " + Chr(13)
    SQL = SQL + "RefReg" + ", " + Chr(13)
    SQL = SQL + "Valor" + ", " + Chr(13)
    SQL = SQL + "ValorDoc" + ", " + Chr(13)
    SQL = SQL + "EmprReg" + ", " + Chr(13)
    SQL = SQL + "Documento" + ", " + Chr(13)
    SQL = SQL + "RefCod" + ", " + Chr(13)
    SQL = SQL + "RefNom" + ", " + Chr(13)
    SQL = SQL + "RefCpf" + ", " + Chr(13)
    SQL = SQL + "RefAux" + ", " + Chr(13)
    SQL = SQL + "RefTipo" + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                              'Tipo
    SQL = SQL + MSqlStr(Redutor) + ", " + Chr(13)                           'RefReg
    SQL = SQL + MSqlNum(Abs(Valor)) + ", " + Chr(13)                        'Valor
    SQL = SQL + MSqlNum(Abs(Valor)) + ", " + Chr(13)                        'ValorDoc
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'EmprReg
    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                'Documento
    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                'RefCod
    SQL = SQL + MSqlStr(Left(Descricao, 30)) + ", " + Chr(13)               'RefNom
    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                'RefCpf
    SQL = SQL + MSqlStr(Classificacao) + ", " + Chr(13)                     'RefAux
    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                'RefTipo
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CCUSTO ***********************************************************************
    '****************************************************************************************************************************
    Sequencia = 0
    For ALoop = 1 To CCustoQtd
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        If Valor > 0 And CCustoVlr(ALoop) > 0 Then ValorCcusto = Abs(CCustoVlr(ALoop))
        If Valor < 0 And CCustoVlr(ALoop) < 0 Then ValorCcusto = Abs(CCustoVlr(ALoop))
        If Valor > 0 And CCustoVlr(ALoop) < 0 Then ValorCcusto = -Abs(CCustoVlr(ALoop))
        If Valor < 0 And CCustoVlr(ALoop) > 0 Then ValorCcusto = -Abs(CCustoVlr(ALoop))
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        SQL = SQL + MSqlStr(CCusto(ALoop)) + ", " + Chr(13)                     'CCusto
        SQL = SQL + MSqlNum(ValorCcusto) + ", " + Chr(13)                       'Valor
        If CCustoVlr(ALoop) < 0 Then
           SQL = SQL + MSqlStr("D") + ") " + Chr(13)                            'DC
        Else
           SQL = SQL + MSqlStr("C") + ") " + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        SQL = SQL + MSqlStr(CCusto(ALoop)) + ", " + Chr(13)                     'CCusto
        SQL = SQL + MSqlNum(ValorCcusto) + ", " + Chr(13)                       'Valor
        If CCustoVlr(ALoop) > 0 Then
           SQL = SQL + MSqlStr("D") + ") " + Chr(13)                            'DC
        Else
           SQL = SQL + MSqlStr("C") + ") " + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
    Next ALoop
    Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Me.Hide
    '****************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************
    If TblCons("OK") <> 0 Then
       MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
   '****************************************************************************
   If AjusteAutomatico = True And AjusteAutomaticoContabil = True Then FrmContAjuste.Show
End Sub


