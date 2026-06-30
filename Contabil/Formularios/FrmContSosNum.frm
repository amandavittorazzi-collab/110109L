VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContSosNum 
   Caption         =   "Organização de Registros e Numeração de Lançamentos Contábeis"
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
   Icon            =   "FrmContSosNum.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6375
      Left            =   -30
      TabIndex        =   0
      Top             =   -30
      Width           =   11505
      Begin VB.CommandButton CmdMenos 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   10830
         TabIndex        =   12
         ToolTipText     =   "Retrocede um mês"
         Top             =   4290
         Width           =   285
      End
      Begin VB.CommandButton CmdMais 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   10830
         TabIndex        =   11
         ToolTipText     =   "Avança um mês"
         Top             =   4500
         Width           =   285
      End
      Begin VB.TextBox TxtDataFin 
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
         Left            =   9600
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   8
         Top             =   4350
         Width           =   1100
      End
      Begin VB.TextBox TxtDataIni 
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
         Left            =   8130
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   6
         Top             =   4350
         Width           =   1100
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   4
         Top             =   4350
         Width           =   1100
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   330
         Top             =   4800
         Width           =   10800
         _ExtentX        =   19050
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
         FillColor       =   255
         Picture         =   "FrmContSosNum.frx":030A
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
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
         Height          =   3360
         Left            =   345
         TabIndex        =   2
         Top             =   780
         Width           =   8000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Organizar"
         Height          =   1000
         Left            =   300
         Picture         =   "FrmContSosNum.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5190
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   7140
         Picture         =   "FrmContSosNum.frx":0BF0
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5250
         Width           =   4000
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   9330
         TabIndex        =   7
         Top             =   4350
         Width           =   120
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Periodo :"
         Height          =   210
         Left            =   7350
         TabIndex        =   5
         Top             =   4350
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Reg.Inicial :"
         Height          =   210
         Left            =   390
         TabIndex        =   3
         Top             =   4350
         Width           =   810
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9240
         Picture         =   "FrmContSosNum.frx":14BA
         Top             =   2310
         Width           =   480
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   3630
         Left            =   8340
         Picture         =   "FrmContSosNum.frx":17C4
         Stretch         =   -1  'True
         Top             =   510
         Width           =   2745
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "ANO/MÊS          INICIAL         FINAL    OBSERVAÇÃO"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   345
         TabIndex        =   1
         Top             =   510
         Width           =   7995
      End
   End
End
Attribute VB_Name = "FrmContSosNum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    If CaminhoOracle <> UsuarioOracle Then
       Me.Hide
       MsgBox "Somente o usuário " + CaminhoOracle + " poderá organizar os registro ...", vbExclamation, "Atenção"
       Unload Me
       Exit Sub
    End If

    Termometro.Visible = False
    Me.Show
    DoEvents
    CarregaRegistro
End Sub
Private Sub CarregaRegistro()
      Screen.MousePointer = vbHourglass
    SQL = "SELECT MIN(Registro) AS Minimo , MAX(Registro) AS Maximo , TO_CHAR(DATA,'RRRR/MM') AS Data" + Chr(13)
    SQL = SQL + " FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " GROUP BY TO_CHAR(DATA,'RRRR/MM')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Lista.Clear
    Max = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "": If TblCons("Maximo") < Max Then Ms = " SEQUÊNCIA INVÁLIDA": GoTo 100
            If MVal(Ult) + 1 <> MVal(TblCons("Minimo")) And Max <> 0 Then Ms = " FORA DE SEQUÊNCIA": GoTo 100
100
            Lista.AddItem (TblCons("Data") + "        " + TblCons("Minimo") + "      " + TblCons("Maximo") + Ms)
            If TblCons("Maximo") > Max Then Max = TblCons("Maximo")
            Ult = TblCons("Maximo")
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Lista.ListIndex = Lista.ListCount - 1
    Screen.MousePointer = 0
End Sub
Private Sub Lista_Click()
    Registro = 0
    On Error GoTo 100
    LstAnt = Lista.List(Lista.ListIndex - 1)
    Registro = MVal(Mid(LstAnt, 32)) + 1
    '******************************************************************************************************************
100
    TxtRegistro = MFormat(Registro, "{##########}")
    '******************************************************************************************************************
    Lst = Lista.List(Lista.ListIndex)
    TxtDataIni = "01/" + Mid(Lst, 6, 2) + "/" + Left(Lst, 4)
    TxtDataFin = MDataUlt(TxtDataIni)
    '******************************************************************************************************************
    SQL = "SELECT MAX(Registro) FROM ContLancamento"
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data < " + MSqlDat("01/" + Mid(Lst, 6, 2) + "/" + Left(Lst, 4))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TxtRegistro <= TblCons(0) Then
       TxtRegistro = MFormat(TblCons(0) + 1, "{##########}")
    End If
    Set TblCons = Nothing
    '******************************************************************************************************************
End Sub
Private Sub TxtRegistro_GotFocus()
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    If TxtRegistro <> "" Then
        MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    End If
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
    TxtDataIni.BackColor = &H80000016
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataIni_LostFocus()
    TxtDataIni.BackColor = &H80000005
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
    TxtDataFin.BackColor = &H80000016
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataFin_LostFocus()
    TxtDataFin.BackColor = &H80000005
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
    End If
End Sub
Private Sub CmdMenos_Click()
    TxtDataFin = Format(MDataUlt(MDataAnt(TxtDataFin)), "DD/MM/YYYY")
    If CDate(TxtDataFin) < CDate(TxtDataIni) Then TxtDataFin = Format(MDataUlt(TxtDataIni), "DD/MM/YYYY")
End Sub
Private Sub CmdMais_Click()
    TxtDataFin = Format(MDataUlt(MDataPrx(TxtDataFin)), "DD/MM/YYYY")
    If CDate(TxtDataFin) > MDataUlt(Date) Then TxtDataFin = Format(MDataUlt(Date), "DD/MM/YYYY")
End Sub
Private Sub CmdOK_Click()
    If Lista.ListIndex < 0 Then
       MsgBox "SELECIONE UM MÊS ...", vbInformation, "Atenção"
       Lista.SetFocus
       Exit Sub
    End If
    '******************************************************************************************************************
    Titulo = Me.Caption
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    Registro = TxtRegistro
    '******************************************************************************************************************
    DataIni = TxtDataIni
    DataFin = TxtDataFin
    '********************************************************************************************************************
    Termometro.Min = 0
    Termometro.Max = 100
    Termometro.Value = 0
    Termometro.Visible = True
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO TEMPORÁRIO ...": DoEvents
    Termometro.Value = 5
    '********************************************************************************************************************
    SQL = "DROP SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "CREATE SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ MINVALUE " + Registro + " CACHE 500"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    Me.Caption = "CRIANDO TABELA TEMPORÁRIA ...": DoEvents
    Termometro.Value = 8
    '********************************************************************************************************************
    SQL = " ALTER TABLE ContLancamento       ADD (REGISTRONEW      VARCHAR2(10) NULL)"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "DESATIVANDO PK/UK ..."
    Termometro.Value = 10
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamento DISABLE CONSTRAINT UK_ContLancamento_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoCCusto DISABLE CONSTRAINT UK_ContLancamentoCCusto_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoCCusto DISABLE CONSTRAINT FK_ContLancamentoCCusto_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoVinculo DISABLE CONSTRAINT UK_ContLancamentoVinculo_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoVinculo DISABLE CONSTRAINT FK_ContLancamentoVinculo_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "RENUMERANDO ..."
    Termometro.Value = 15
    '********************************************************************************************************************
    SQL = "UPDATE  ContLancamento SET REGISTRONEW = Trim(To_Char(" + "T" + UsuarioCodigo + "_RODA_SEQ.NEXTVAL , '0000000000'))"
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "DROP SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " CREATE INDEX REGISTRONEW ON ContLancamento (REGISTRONEW) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    Arquivo.BeginTrans
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO C.CUSTO ...  ": DoEvents
    Termometro.Value = 30
    '********************************************************************************************************************
    SQL = " UPDATE ContLancamentoCCusto A SET " + Chr(13)
    SQL = SQL + " Registro   = (SELECT B.REGISTRONEW" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = A.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = A.Empresa" + Chr(13)
    SQL = SQL + "                AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = A.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = A.Empresa" + Chr(13)
    SQL = SQL + "                AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
   '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO VINCULOS ...  ": DoEvents
    Termometro.Value = 45
    '********************************************************************************************************************
    SQL = " UPDATE ContLancamentoVinculo A SET " + Chr(13)
    SQL = SQL + " Registro   = (SELECT B.REGISTRONEW" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = A.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = A.Empresa" + Chr(13)
    SQL = SQL + "                AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = A.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = A.Empresa" + Chr(13)
    SQL = SQL + "                AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO LANÇAMENTOS CONTÁBEIS...": DoEvents
    Termometro.Value = 60
    '********************************************************************************************************************
    SQL = "UPDATE  ContLancamento SET Registro = REGISTRONEW "
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
     '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO GEMS ...": DoEvents
    Termometro.Value = 80
    '********************************************************************************************************************
    SQL = " UPDATE EstGems A SET " + Chr(13)
    SQL = SQL + " RegContabil = (SELECT B.Registro" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '1'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '1'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO FINANCEIRO ...": DoEvents
    Termometro.Value = 84
    '********************************************************************************************************************
    SQL = " UPDATE FinMovimento A SET " + Chr(13)
    SQL = SQL + " RegContabil = (SELECT B.Registro" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '2'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '2'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL) '
    '********************************************************************************************************************
    

    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO ESTOQUE...": DoEvents
    Termometro.Value = 88
    '********************************************************************************************************************
    SQL = " UPDATE EstGems A SET " + Chr(13)
    SQL = SQL + " RegContabil = (SELECT B.Registro" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '4'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '4'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO VENDAS...": DoEvents
    Termometro.Value = 92
    '********************************************************************************************************************
    SQL = " UPDATE VendaPedido A SET " + Chr(13)
    SQL = SQL + " RegContabil = (SELECT B.Registro" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '6'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '6'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "AJUSTANDO NUMERAÇÃO ECFS ...  ": DoEvents
    Termometro.Value = 96
    '********************************************************************************************************************
    SQL = " UPDATE VendaEcf A SET " + Chr(13)
    SQL = SQL + " RegContabil = (SELECT B.Registro" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '7'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "                FROM ContLancamento B,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + "                WHERE B.Registro = V.Registro" + Chr(13)
    SQL = SQL + "                AND   B.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + "                AND   B.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                AND   B.Vinculado = '7'" + Chr(13)
    SQL = SQL + "                AND   B.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "                AND   A.Registro = V.RefReg" + Chr(13)
    SQL = SQL + "              )"
    ErrSqlOk = True: AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    Termometro.Value = 100
    Arquivo.CommitTrans
    '******************************************************************************************************************
    GoTo 2000
1000
    Arquivo.RollbackTrans
    '******************************************************************************************************************
    Screen.MousePointer = 0
    Termometro.Value = Termometro.Max
    Me.Hide
    MsgBox "NÃO FOI POSSÍVEL AJUSTAR AS NUMERAÇÕES ," + Chr(13) + Chr(13) + "            ANALISE AS NUMERAÇÕES ," + Chr(13) + Chr(13) + "   TENTE UM PERÍODO FINAL DIFERENTE ...", vbCritical, "Atenção ! ! !"
    Me.Show: DoEvents
    '******************************************************************************************************************
2000
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    Termometro.Visible = False
   '********************************************************************************************************************
    Me.Caption = "REMOVENDO TABELA TEMPORÁRIA ...": DoEvents
    '********************************************************************************************************************
    SQL = " ALTER TABLE ContLancamento  SET  UNUSED (REGISTRONEW) CASCADE CONSTRAINTS"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = "ATIVANDO PK/UK ..."
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamento ENABLE CONSTRAINT UK_ContLancamento_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoCCusto ENABLE CONSTRAINT UK_ContLancamentoCCusto_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoCCusto ENABLE CONSTRAINT FK_ContLancamentoCCusto_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoVinculo ENABLE CONSTRAINT UK_ContLancamentoVinculo_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = "ALTER TABLE ContLancamentoVinculo ENABLE CONSTRAINT FK_ContLancamentoVinculo_CHAVE"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Me.Caption = Titulo
    '********************************************************************************************************************
    Screen.MousePointer = 0
    '********************************************************************************************************************
    CarregaRegistro
End Sub
'********************************************************************************************************************
Private Sub CmdCancel_Click()
    Unload Me
End Sub
'********************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



