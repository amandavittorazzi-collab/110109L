VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmContRateioLanc 
   Caption         =   "Lançamentos-Rateios de Lançamentos Contábeis"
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
   Icon            =   "FrmContRateioLanc.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6315
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11385
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   450
         Picture         =   "FrmContRateioLanc.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5130
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6780
         Picture         =   "FrmContRateioLanc.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5160
         Width           =   4000
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   510
         Top             =   4200
         Visible         =   0   'False
         Width           =   5685
         _ExtentX        =   10028
         _ExtentY        =   503
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   -2147483635
         Picture         =   "FrmContRateioLanc.frx":149E
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblPeriodo 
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
         Height          =   345
         Left            =   1440
         TabIndex        =   4
         Top             =   3540
         Width           =   3795
      End
      Begin VB.Image Image2 
         Height          =   1440
         Left            =   2520
         Picture         =   "FrmContRateioLanc.frx":14BA
         Stretch         =   -1  'True
         Top             =   1980
         Width           =   1470
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   $"FrmContRateioLanc.frx":17C4
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   1095
         Left            =   630
         TabIndex        =   3
         Top             =   630
         Width           =   5145
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3945
         Left            =   6510
         Picture         =   "FrmContRateioLanc.frx":186B
         Stretch         =   -1  'True
         Top             =   540
         Width           =   3825
      End
   End
End
Attribute VB_Name = "FrmContRateioLanc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub CmdOk_Click()
    If TabelaExiste("VI_SL_SUPERUS") Then
        '************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}" & Chr(13) & "Somente Rateio não Disponível.", vbInformation, "Mensagem..."
            CmdOK.Enabled = False
            Set TblCons = Nothing
            Exit Sub
        End If
        '************************************************************************************************************************
    End If
    CmdOK.Enabled = False
    CmdCancel.Enabled = False
    Me.Hide
    Msg = MsgBox("DESEJA REALMENTE RATEAR AGORA  ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        CalculoAutomatico = True
        Transfer = "": Me.Hide
        SelDataIni = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
        SelDataFin = MDataUlt(Format(TblWorkEmp("Data"), "MM/YYYY"))
        FrmSelDataPeriodo.Show 1
        Ratear
    End If
    Unload Me
End Sub
Private Sub Ratear()
        Me.Show
        DoEvents
        '****************************************************************************************************************************
        If Transfer = "" Then Exit Sub
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        DtIni = Left(Transfer, 10)
        DtFin = Right(Transfer, 10)
        '****************************************************************************************************************************
        LblPeriodo = DtIni + " a " + DtFin: DoEvents
        '****************************************************************************************************************************
        SQL = "SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DtIni) + " AND " + MSqlDat(DtFin) + Chr(13)
        SQL = SQL + " AND  (Debite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                  WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + "       OR" + Chr(13)
        SQL = SQL + "       Credite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                   WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + "      )"
        '****************************************************************************************************************************
        RegCount = PSqlCount(SQL)
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = RegCount * 1.2
        Termometro.Visible = True
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        SQL = "UPDATE  ContLancamento SET  " + Chr(13)
        SQL = SQL + " Rateio = NULL" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DtIni) + " AND " + MSqlDat(DtFin)
        AbreTabela.SqlSELECT (SQL)
        Termometro.Value = RegCount * 0.1
        '****************************************************************************************************************************
        SQL = "DELETE  ContLancamentoCCusto  " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Registro IN(SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                   WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   AND   Data BETWEEN " + MSqlDat(DtIni) + " AND " + MSqlDat(DtFin) + Chr(13)
        SQL = SQL + "                   AND  (Debite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                                    WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    )" + Chr(13)
        SQL = SQL + "                         OR" + Chr(13)
        SQL = SQL + "                         Credite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                                     WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    )" + Chr(13)
        SQL = SQL + "                        )" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Termometro.Value = RegCount * 0.1
        '****************************************************************************************************************************
        SQL = "SELECT Registro,Debite,Credite,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DtIni) + " AND " + MSqlDat(DtFin) + Chr(13)
        SQL = SQL + " AND  (Debite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                  WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + "       OR" + Chr(13)
        SQL = SQL + "       Credite IN (SELECT Redutor FROM ContRateio" + Chr(13)
        SQL = SQL + "                   WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + "      )" + Chr(13)
        SQL = SQL + " ORDER BY Registro"
        Set TblConsLcto = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsLcto.EOF) Then
            TblConsLcto.MoveFirst
            While Not (TblConsLcto.EOF)
                '****************************************************************************************************************************
                Me.Caption = Tit + "  INCLUINDO RATEIO DE C.CUSTO ...   " + TblConsLcto("Registro")
                '****************************************************************************************************************************
                Sequencia = 0
                ItemDebito = 0: SdoDebito = TblConsLcto("Valor")
                ItemCredito = 0: SdoCredito = TblConsLcto("Valor")
                '************************************************************************************************
                '****************************** DEBITO **********************************************************
                '************************************************************************************************
                SQL = " SELECT CCusto,Rateio FROM ContRateio " + Chr(13)
                SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = " + MSqlStr(TblConsLcto("Debite"))
                Itens = PSqlCount(SQL)
                Set TblConsRat = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsRat.EOF) Then
                    TblConsRat.MoveFirst
                    While Not (TblConsRat.EOF)
                        ItemDebito = ItemDebito + 1
                        If Itens = ItemDebito Then
                           Valor = SdoDebito
                        Else
                           Valor = Int(TblConsLcto("Valor") * TblConsRat("Rateio")) / 100
                        End If
                        SdoDebito = SdoDebito - Valor
                        '************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '************************************************************************************************
                        CCusto = TblConsRat("CCusto")
                        '********************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(TblConsLcto("Registro")) + ", " + Chr(13)           'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************
                        TblConsRat.MoveNext
                    Wend
                End If
                If SdoDebito > 0 Then
                    '************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '********************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsLcto("Registro")) + ", " + Chr(13)           'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                           'CCusto
                    SQL = SQL + MSqlNum(SdoDebito) + ", " + Chr(13)                         'Valor
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************
                End If
                '************************************************************************************************
                '****************************** CREDITO *********************************************************
                '************************************************************************************************
                SQL = " SELECT CCusto,Rateio FROM ContRateio " + Chr(13)
                SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = " + MSqlStr(TblConsLcto("Credite"))
                Itens = PSqlCount(SQL)
                Set TblConsRat = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsRat.EOF) Then
                    TblConsRat.MoveFirst
                    While Not (TblConsRat.EOF)
                        ItemCredito = ItemCredito + 1
                        If Itens = ItemCredito Then
                           Valor = SdoCredito
                        Else
                           Valor = Int(TblConsLcto("Valor") * TblConsRat("Rateio")) / 100
                        End If
                        SdoCredito = SdoCredito - Valor
                        '************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '************************************************************************************************
                        CCusto = TblConsRat("CCusto")
                        '********************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(TblConsLcto("Registro")) + ", " + Chr(13)           'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************
                        TblConsRat.MoveNext
                    Wend
                End If
                If SdoCredito > 0 Then
                    '************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '********************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsLcto("Registro")) + ", " + Chr(13)           'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                           'CCusto
                    SQL = SQL + MSqlNum(SdoCredito) + ", " + Chr(13)                        'Valor
                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************
                End If
                '****************************************************************************************************************************
                SQL = "UPDATE  ContLancamento SET  " + Chr(13)
                SQL = SQL + " Rateio = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " WHERE Registro  =  " + MSqlStr(TblConsLcto("Registro")) + Chr(13)
                SQL = SQL + " AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa"))
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************
                TblConsLcto.MoveNext
                '********************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '********************************************************************************************
            Wend
            Set TblConsLcto = Nothing
        End If
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub


