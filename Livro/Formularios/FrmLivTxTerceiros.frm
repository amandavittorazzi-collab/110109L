VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivTxTerceiros 
   Caption         =   "Exportação de Dados de Sistemas de Terceiros"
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
   Icon            =   "FrmLivTxTerceiros.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6480
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11475
      Begin Threed.SSCheck ChkRegistro 
         Height          =   255
         Left            =   3900
         TabIndex        =   20
         Top             =   3690
         Width           =   3465
         _Version        =   65536
         _ExtentX        =   6112
         _ExtentY        =   450
         _StockProps     =   78
         Caption         =   "Destacar Registro para Conferência"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton CmdUnificar 
         Caption         =   "(+)         UNIFICAR OS ARQUIVOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   180
         TabIndex        =   19
         Top             =   5700
         Width           =   5500
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   285
         Left            =   3000
         TabIndex        =   16
         Top             =   4500
         Width           =   5010
      End
      Begin VB.CheckBox CkOpt 
         Caption         =   "Saidas Base Ecf"
         Height          =   375
         Index           =   2
         Left            =   3000
         TabIndex        =   14
         Top             =   2800
         Width           =   2595
      End
      Begin VB.CheckBox CkOpt 
         Caption         =   "Saidas Base Pedidos"
         Height          =   375
         Index           =   1
         Left            =   3000
         TabIndex        =   13
         Top             =   2400
         Width           =   2595
      End
      Begin VB.CheckBox CkOpt 
         Caption         =   "Entradas"
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   12
         Top             =   2000
         Width           =   1125
      End
      Begin VB.TextBox TxtInicial 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3780
         MaxLength       =   10
         TabIndex        =   9
         Top             =   1200
         Width           =   1200
      End
      Begin VB.TextBox TxtFinal 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5325
         MaxLength       =   10
         TabIndex        =   11
         Top             =   1200
         Width           =   1200
      End
      Begin VB.Frame Frame2 
         Height          =   5235
         Left            =   210
         TabIndex        =   1
         Top             =   210
         Width           =   2595
         Begin VB.OptionButton OptArq 
            Caption         =   "SAP"
            DragMode        =   1  'Automatic
            Enabled         =   0   'False
            ForeColor       =   &H00808080&
            Height          =   285
            Index           =   6
            Left            =   100
            TabIndex        =   7
            Top             =   2000
            Width           =   2055
         End
         Begin VB.OptionButton OptArq 
            Caption         =   "Contmatic"
            Height          =   285
            Index           =   1
            Left            =   120
            TabIndex        =   2
            Top             =   500
            Width           =   2055
         End
         Begin VB.OptionButton OptArq 
            Caption         =   "RMS"
            DragMode        =   1  'Automatic
            Enabled         =   0   'False
            ForeColor       =   &H00808080&
            Height          =   285
            Index           =   5
            Left            =   100
            TabIndex        =   6
            Top             =   1700
            Width           =   2055
         End
         Begin VB.OptionButton OptArq 
            Caption         =   "Microsiga"
            DragMode        =   1  'Automatic
            Enabled         =   0   'False
            ForeColor       =   &H00808080&
            Height          =   285
            Index           =   4
            Left            =   100
            TabIndex        =   5
            Top             =   1400
            Width           =   2055
         End
         Begin VB.OptionButton OptArq 
            Caption         =   "JdEdwards"
            DragMode        =   1  'Automatic
            Enabled         =   0   'False
            ForeColor       =   &H00808080&
            Height          =   285
            Index           =   3
            Left            =   100
            TabIndex        =   4
            Top             =   1100
            Width           =   2055
         End
         Begin VB.OptionButton OptArq 
            Caption         =   "DataSul"
            DragMode        =   1  'Automatic
            Enabled         =   0   'False
            ForeColor       =   &H00808080&
            Height          =   285
            Index           =   2
            Left            =   100
            TabIndex        =   3
            Top             =   800
            Width           =   2055
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   600
         Left            =   5800
         Picture         =   "FrmLivTxTerceiros.frx":014A
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5700
         Width           =   5500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   600
         Left            =   180
         Picture         =   "FrmLivTxTerceiros.frx":0454
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5700
         UseMaskColor    =   -1  'True
         Width           =   5500
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   315
         Left            =   3030
         Top             =   5100
         Visible         =   0   'False
         Width           =   7590
         _ExtentX        =   13388
         _ExtentY        =   556
         BackColor       =   16777215
         ForeColor       =   64
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivTxTerceiros.frx":0D1E
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   2970
         TabIndex        =   15
         Top             =   4290
         Width           =   1545
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4560
         Left            =   8280
         Picture         =   "FrmLivTxTerceiros.frx":0D3A
         Top             =   360
         Width           =   2310
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Periodo :"
         Height          =   210
         Left            =   3000
         TabIndex        =   8
         Top             =   1230
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   5085
         TabIndex        =   10
         Top             =   1200
         Width           =   120
      End
   End
End
Attribute VB_Name = "FrmLivTxTerceiros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cfop As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtInicial = MDataPri(TblWorkEmp("Data"))
    TxtFinal = MDataUlt(TblWorkEmp("Data"))
End Sub
Private Sub OptArq_Click(Index As Integer)
    '****************************************************************************************************************************
    TxtArquivo = UCase("F:\" + OptArq(Index).Caption + "_" + TblWorkEmp("Empresa") + "_" + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
End Sub
Private Sub TxtInicial_GotFocus()
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys " + {TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If Len(TxtInicial) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    End If
End Sub
Private Sub TxtFinal_GotFocus()
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
    TxtFinal.BackColor = &H80000016
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys " + {TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If Len(TxtFinal) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    End If
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys " + {TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
    If Mid(TxtArquivo, 2, 2) <> ":\" Then
        TxtArquivo.SetFocus
    End If
    If Right(TxtArquivo, 4) <> ".TXT" Then
        TxtArquivo.SetFocus
    End If
End Sub
Private Sub CmdImpOk_Click()
    If CkOpt(0).Value = 0 And CkOpt(1).Value = 0 And CkOpt(2).Value = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If CkOpt(0).Value = 1 Then
        Arq = Replace(UCase(TxtArquivo), ".TXT", "_ENT.TXT")
        Open Arq For Output As #1
        '************************************************************************************************************************
        SQL = " SELECT * FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   TipoGems IN('1','2')" + Chr(13)
        SQL = SQL + " AND   Cfop <>'0000'" + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        'SQL = SQL + " AND   Registro IN  ('02011106')"                                     '  <<<<<<<<< -------- DESMARQUE PARA TESTE
        SQL = SQL + " ORDER BY Data"
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL) + 1
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsGems.EOF) Then
            TblConsGems.MoveFirst
            While Not (TblConsGems.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                '****************************************************************************************************************
                '****************************************************************************************************************
                SQL = " SELECT SUM(IcmsOutras + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("102") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                VrOutrasSt102 = MVal(TblConsGemsFiscais(0))
                Set TblConsGemsFiscais = Nothing
                '*********************************************************************************************************
                'SQL = " SELECT SUM(IcmsOutras + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = " SELECT SUM(IcmsOutras) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("403") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                '-- VrOutrasSt403 = MVal(TblConsGemsFiscais(0)) + MVal(TblConsGems("IcmsSt"))
                VrOutrasSt403 = MVal(TblConsGemsFiscais(0))
                Set TblConsGemsFiscais = Nothing
                '**************************************************************************************************************
                SQL = " SELECT SUM(IcmsOutras + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("409") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                VrIcmsRetido409 = MVal(TblConsGemsFiscais(0)) + MVal(TblConsGems("IcmsSt"))
                Set TblConsGemsFiscais = Nothing
                '**************************************************************************************************************
                SQL = " SELECT SUM(IcmsSt) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("910") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblConsGemsFiscais.EOF)) Then
                    VrOutrasSt910 = MVal(TblConsGemsFiscais(0))
                End If
                Set TblConsGemsFiscais = Nothing
                '***************************************************************************************************************
                SQL = " SELECT SUM(DESCONTO) FROM EstGemsItem " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                Set TblConsGemsItens = AbreTabela.SqlSELECT(SQL)
                VrDesconto = MVal(TblConsGemsItens(0))
                Set TblConsGemsItens = Nothing
                '***************************************************************************************************************
                SQL = " SELECT SUM(IcmsOutras + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("409") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblConsGemsFiscais(0))) Then
                    VrOutrasSt409 = MVal(TblConsGemsFiscais(0)) + MVal(TblConsGems("IcmsSt"))                      '-- Transferencia
                Else
                    VrOutrasSt409 = MVal(TblConsGemsFiscais(0))
                End If
                Set TblConsGemsFiscais = Nothing
                '***************************************************************************************************************
                SQL = " SELECT SUM(IcmsOutras + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Cfop,2) = " + MSqlStr("152") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblConsGemsFiscais(0))) Then
                    VrOutrasSt152 = MVal(TblConsGemsFiscais(0)) + MVal(TblConsGems("IcmsSt"))                      '-- Transf.Trib.
                Else
                    VrOutrasSt152 = MVal(TblConsGemsFiscais(0))                       '-- Transf.Trib.
                End If
                Set TblConsGemsFiscais = Nothing
                '***************************************************************************************************************
                SQL = " SELECT SUM(IcmsIsento + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                VrIcmsIsento = MVal(TblConsGemsFiscais(0))
                Set TblConsGemsFiscais = Nothing
                '****************************************************************************************************************
                SQL = " SELECT SUM(IcmsBase + IpiImposto) FROM EstGemsFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + " AND   Aliquota <> " + MSqlNum(0) + Chr(13)
                Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                VrIcmsTributado = MVal(TblConsGemsFiscais(0))
                Set TblConsGemsFiscais = Nothing
                '****************************************************************************************************************
                IpiOk = False
                Fases = 1
                If VrOutrasSt403 <> 0 Then Fases = 2
                If VrOutrasSt409 <> 0 Then Fases = 2
                If VrIcmsTributado <> 0 Then FaseIni = 1 Else FaseIni = 2
                If VrOutrasSt403 = 0 And VrIcmsTributado = 0 And VrIcmsIsento <> 0 Then FaseIni = 1
                If VrOutrasSt102 <> 0 And VrIcmsTributado = 0 And VrIcmsIsento = 0 Then FaseIni = 1
                '****************************************************************************************************************
                For Fase = FaseIni To Fases
                    Print #1, "R1";                                                                                                  '001/002 COD.Registro
                    Print #1, Format(TblConsGems("DocumentoData"), "DDMM");                                                          '003/006 DATA DOCUMENTO(DDMM)
                    Print #1, Format(TblConsGems("Data"), "DDMM");                                                                   '007/010 DATA ENTRADA (DDMM)
                    Print #1, String(2, " ");                                                                                        '011/012 FILLER
                    Print #1, MLeftSt(TblConsGems("DocumentoEspecie"), 3);                                                           '013/015 ESPECIE DOCUMENTO
                    If TblConsGems("DocumentoSerie") = "UN" Or IsNull(TblConsGems("DocumentoSerie")) Then
                        Print #1, "  1";                                                                                             '016/018 SERIE DOCUMENTO
                    Else
                        Print #1, MRightSt(TblConsGems("DocumentoSerie"), 3);
                    End If
                    Print #1, MLeftSt(TblConsGems("Documento"), 6);                                                                  '019/024 NUMERO DOCUMENTO
                    Print #1, String(6, "0");                                                                                        '025/030 ZEROS
                    If Fase = 1 Then
                       Cfop = MRightSt(TblConsGems("Cfop"), 5)
                       Print #1, MRightSt(TblConsGems("Cfop"), 5);                                                                   '031/035 CFOP
                    Else
                       If Right(TblConsGems("Cfop"), 3) = "403" Or Right(TblConsGems("Cfop"), 3) = "102" Then
                            Print #1, " " + Left(TblConsGems("Cfop"), 1) + "403";
                            Cfop = Left(TblConsGems("Cfop"), 1) + "403"
                       Else
                            Print #1, " " + Left(TblConsGems("Cfop"), 1) + "409";
                            Cfop = Left(TblConsGems("Cfop"), 1) + "409"
                       End If
                    End If
                    If Fase = 1 Then
                       If (TblConsGems("ValorContabil") - VrOutrasSt102 - VrOutrasSt403) * 100 = 0 Then
                            Print #1, MFormat((TblConsGems("ValorContabil") + TblConsGems("Ipi")) * 100, "############");
                       Else
                            Print #1, MFormat((TblConsGems("ValorContabil") + TblConsGems("Ipi") - VrOutrasSt102 - VrOutrasSt403 - VrOutrasSt409) * 100, "############");
                       End If
                    Else
                       If VrOutrasSt403 > 0 Then
                            Print #1, MFormat((VrOutrasSt403 + VrOutrasSt409 + TblConsGems("Ipi")) * 100, "############");
                       Else
                            Print #1, MFormat((VrOutrasSt409 + TblConsGems("Ipi")) * 100, "############");
                       End If
                    End If
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM EstGemsFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(7)
                    Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsGemsFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '048/059 ICMSBASE
                        Print #1, MFormat(70000, "######");                                                                          '060/065 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '066/077 Imposto
                        Print #1, MFormat(0, "############");                                                                        '078/089 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '090/101 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsGemsFiscais("IcmsBase") * 100, "############");                                     '048/059 ICMSBASE
                        Print #1, MFormat(70000, "######");                                                                          '060/065 ALIQUOTA
                        Imposto = Round(TblConsGemsFiscais("IcmsBase") * TblConsGemsFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '066/077 Imposto
                        Print #1, MFormat(TblConsGemsFiscais("IcmsIsento") * 100, "############");                                   '078/089 ICMSIsento
                        Print #1, MFormat(TblConsGemsFiscais("IcmsOutras") * 100, "############");                                   '090/101 ICMSOutras
                    End If
                    Set TblConsGemsFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM EstGemsFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(12)
                    Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsGemsFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '102/113 ICMSBASE
                        Print #1, MFormat(120000, "######");                                                                         '114/119 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '120/131 Imposto
                        Print #1, MFormat(0, "############");                                                                        '132/143 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '144/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsGemsFiscais("IcmsBase") * 100, "############");                                     '102/113 ICMSBASE
                        Print #1, MFormat(120000, "######");                                                                         '114/119 ALIQUOTA
                        Imposto = Round(TblConsGemsFiscais("IcmsBase") * TblConsGemsFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '120/131 Imposto
                        Print #1, MFormat(TblConsGemsFiscais("IcmsIsento") * 100, "############");                                   '132/143 ICMSIsento
                        Print #1, MFormat(TblConsGemsFiscais("IcmsOutras") * 100, "############");                                   '144/155 ICMSOutras
                    End If
                    Set TblConsGemsFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM EstGemsFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(18)
                    Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsGemsFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '156/167 ICMSBASE
                        Print #1, MFormat(180000, "######");                                                                         '168/173 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '174/185 Imposto
                        Print #1, MFormat(0, "############");                                                                        '186/197 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '198/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsGemsFiscais("IcmsBase") * 100, "############");                                     '156/167 ICMSBASE
                        Print #1, MFormat(180000, "######");                                                                         '168/173 ALIQUOTA
                        Imposto = Round(TblConsGemsFiscais("IcmsBase") * TblConsGemsFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '168/173 Imposto
                        Print #1, MFormat(TblConsGemsFiscais("IcmsIsento") * 100, "############");                                   '186/197 ICMSIsento
                        Print #1, MFormat(TblConsGemsFiscais("IcmsOutras") * 100, "############");                                   '198/209 ICMSOutras
                    End If
                    Set TblConsGemsFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM EstGemsFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(25)
                    Set TblConsGemsFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsGemsFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '210/221 ICMSBASE
                        Print #1, MFormat(250000, "######");                                                                         '222/227 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '228/239 Imposto
                        Print #1, MFormat(0, "############");                                                                        '240/251 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '252/263 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsGemsFiscais("IcmsBase") * 100, "############");                                     '210/221 ICMSBASE
                        Print #1, MFormat(250000, "######");                                                                         '222/227 ALIQUOTA
                        Imposto = Round(TblConsGemsFiscais("IcmsBase") * TblConsGemsFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '228/251 Imposto
                        Print #1, MFormat(TblConsGemsFiscais("IcmsIsento") * 100, "############");                                   '240/251 ICMSIsento
                        Print #1, MFormat(TblConsGemsFiscais("IcmsOutras") * 100, "############");                                   '252/263 ICMSOutras
                    End If
                    Set TblConsGemsFiscais = Nothing
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    If Fase = 1 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat(VrIcmsIsento * 100, "############");                                                       '294/305 ICMSIsento
                        Select Case MRightSt(TblConsGems("Cfop"), 3)
                            Case "102"
                                Print #1, MFormat(VrOutrasSt102 * 100, "############");                                              '306/317 ICMSOutras
                            Case "152"
                                Print #1, MFormat(VrOutrasSt152 * 100, "############");                                              '306/317 ICMSOutras
                            Case "910"
                                Print #1, MFormat(VrOutrasSt910 * 100, "############");                                          '306/317 ICMSOutras
                            End Select
                    End If
                    '****************************************************************************************************************
                    If Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat(0, "############");                                                                        '294/305 ICMSIsento
                        Select Case MRightSt(TblConsGems("Cfop"), 3)
                            Case "102"
                                If VrOutrasSt403 <> 0 Then
                                    Print #1, MFormat(VrOutrasSt403 * 100, "############");                                              '306/317 ICMSOutras
                                Else
                                    Print #1, MFormat(0, "############");                                                                '306/317 ICMSOutras
                                End If
                            Case "403"
                                Print #1, MFormat(VrOutrasSt403 * 100, "############");                                              '306/317 ICMSOutras
                            Case "152"
                                Print #1, MFormat(VrOutrasSt409 * 100, "############");                                              '306/317 ICMSOutras
                            Case "910"
                                Print #1, MFormat(0, "############");                                              '306/317 ICMSOutras
                        End Select
                    End If
                    '****************************************************************************************************************
                    If IpiOk = False Then
                        Print #1, MFormat(0, "############");                                                                        '318/329 BASEIPI
                        Print #1, MFormat(TblConsGems("Ipi") * 100, "############");                                                 '330/341 VRIPI
                        Print #1, MFormat(0, "############");                                                                        '342/353 ISENTASIPI
                        Print #1, MFormat(0, "############");                                                                        '354/365 OutrasIPI
                        Print #1, MFormat(0, "############");                                                                        '366/377 IPINÃOAPROVEITAVEL
                        If Cfop = "1403" Then
                            Print #1, MFormat(VrIcmsRetido409 * 100, "############");                                                '378/389 ICMSNAFONTE
                        Else
                            Print #1, MFormat(0, "############");                                                                    '378/389 ICMSNAFONTE
                        End If
                        Print #1, MFormat(0, "############");                                                                        '390/401 VALORBASECALCULOST
                        IpiOk = True
                    Else
                        Print #1, MFormat(0, "############");                                                                        '318/329 BASEIPI
                        Print #1, MFormat(0, "############");                                                                        '330/341 VRIPI
                        Print #1, MFormat(0, "############");                                                                        '342/353 ISENTASIPI
                        Print #1, MFormat(0, "############");                                                                        '354/365 OutrasIPI
                        Print #1, MFormat(0, "############");                                                                        '366/377 IPINÃOAPROVEITAVEL
                        If Cfop = "1403" Then
                            Print #1, MFormat(VrIcmsRetido409 * 100, "############");                                                '378/389 ICMSNAFONTE
                        Else
                            Print #1, MFormat(0, "############");                                                                    '378/389 ICMSNAFONTE
                        End If
                        Print #1, MFormat(0, "############");                                                                        '390/401 VALORBASECALCULOST
                    End If
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "############");                                                                            '402/413 VALORVISTA
                    Print #1, MFormat(0, "############");                                                                            '414/425 VALORPRAZO
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "############");                                                                            '426/437 IsentoDEPIS
                    Print #1, "0";                                                                                                   '438/438 CONTRIBUINTE
                    Print #1, "00";                                                                                                  '439/440 TIPONOTA
                    Print #1, "00";                                                                                                  '441/442 COD.CONTABILDESPESA
                    Print #1, String(14, " ");                                                                                       '443/456 OBSERVACAO
                    '****************************************************************************************************************
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " F.Razao AS Razao,F.CnpjCpf AS CnpjCpf,F.IeRg AS IeRg,F.ContaContabil AS ContaContabil,C.Nome AS Cidade,C.UF AS UF" + Chr(13)
                    SQL = SQL + " FROM CadFornecedor F,Cep C" + Chr(13)
                    SQL = SQL + " WHERE F.Cep = C.Codigo" + Chr(13)
                    SQL = SQL + " AND F.Codigo = " + MSqlStr(TblConsGems("DocumentoEmitente")) + Chr(13)
                    Set TblConsDest = AbreTabela.SqlSELECT(SQL)
                    Razao = TblConsDest("Razao")
                    CnpjCpf = TblConsDest("CnpjCpf")
                    IeRg = Replace(Replace(TblConsDest("IeRg"), ".", ""), "-", "")
                    Cidade = TblConsDest("Cidade")
                    UF = TblConsDest("UF")
                    ContaContabil = TblConsDest("ContaContabil")
                    Set TblConsDest = Nothing
                    '****************************************************************************************************************
                    Print #1, MFormat(CnpjCpf, "{##############}");                                                                  '457/470 CNPJEMITENTE
                    Print #1, MRightSt(IeRg, 16);                                                                                    '471/486 IEEMITENTE
                    Print #1, MLeftSt(Razao, 35);                                                                                    '487/521 RAZAOSOCIAL
                    Print #1, MFormat(CnpjCpf, "{##################}");                                                              '522/539 CONTACONTABILFORNECEDOR
                    Print #1, UF;                                                                                                    '540/541 UF
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "####");                                                                                    '542/545 NUM.MUNICIPIO
                    If FaseIni = Fases Or Fase = 1 Then
                        Print #1, MFormat(VrDesconto * 100, "############");                                                         '546/557 ICMSNAFONTE
                        Print #1, String(38, " ");                                                                                   '558/595 BRANCO
                    Else
                        Print #1, MFormat(0, "############");
                        Print #1, String(38, " ");                                                                                   '546/595 ZEROS
                    End If
                    Print #1, ".";                                                                                                   '596/596 PONTO
                    Print #1,
                Next Fase
                If ChkRegistro.Value = True Then Print #1, "               REGISTRO:" + TblConsGems("Registro");
                TblConsGems.MoveNext
            Wend
        End If
        Set TblConsGems = Nothing
        Close
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If CkOpt(1).Value = 1 Then
        Arq = Replace(UCase(TxtArquivo), ".TXT", "_SAI.TXT")
        Open Arq For Output As #1
        '************************************************************************************************************************
        SQL = " SELECT * FROM VendaPedido " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   EntSai IN('S')" + Chr(13)
        SQL = SQL + " AND   Cfop <>'0000'" + Chr(13)
        SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
        'SQL = SQL + " AND   Nota IN ('007131')" + Chr(13)
        SQL = SQL + " AND   DataPedido BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " ORDER BY DataPedido"
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL) + 1
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPedido.EOF) Then
            TblConsPedido.MoveFirst
            While Not (TblConsPedido.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                '****************************************************************************************************************
                '****************************************************************************************************************
                If Right(TblConsPedido("Cfop"), 3) <> "929" Then
                       '*********************************************************************************************************
                       SQL = " SELECT SUM(IcmsOutras) FROM VendaPedidoFiscais " + Chr(13)
                       SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                       SQL = SQL + " AND   Cfop = " + MSqlStr("5102") + Chr(13)
                       SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                       Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                       VrOutrasSt5102 = MVal(TblConsPedidoFiscais(0))
                       Set TblConsPedidoFiscais = Nothing
                        '*********************************************************************************************************
                       SQL = " SELECT SUM(IcmsOutras) FROM VendaPedidoFiscais " + Chr(13)
                       SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                       SQL = SQL + " AND   Cfop = " + MSqlStr("5152") + Chr(13)
                       SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                       Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                       VrOutrasSt5152 = MVal(TblConsPedidoFiscais(0))
                       Set TblConsPedidoFiscais = Nothing
                       '*********************************************************************************************************
                       SQL = " SELECT SUM(IcmsOutras) FROM VendaPedidoFiscais " + Chr(13)
                       SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                       SQL = SQL + " AND   Cfop = " + MSqlStr("5405") + Chr(13)
                       SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                       Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                       VrOutrasSt5405 = MVal(TblConsPedidoFiscais(0))
                       Set TblConsPedidoFiscais = Nothing
                       '*********************************************************************************************************
                       SQL = " SELECT SUM(IcmsOutras) FROM VendaPedidoFiscais " + Chr(13)
                       SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                       SQL = SQL + " AND   Cfop = " + MSqlStr("5409") + Chr(13)
                       SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                       Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                       VrOutrasSt5409 = MVal(TblConsPedidoFiscais(0)) + VrOutrasSt5152
                       VrOutrasSt5152 = 0
                       Set TblConsPedidoFiscais = Nothing
                       '*********************************************************************************************************
                       SQL = " SELECT SUM(IcmsIsento) FROM VendaPedidoFiscais " + Chr(13)
                       SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                       SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                       Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                       VrIcmsIsento = MVal(TblConsPedidoFiscais(0))
                       Set TblConsPedidoFiscais = Nothing
                       '*********************************************************************************************************
                End If
                '****************************************************************************************************************
                '****************************************************************************************************************
                '****************************************************************************************************************
                Fases = 1: If VrOutrasSt5405 + VrOutrasSt5409 <> 0 Then Fases = 2
                '****************************************************************************************************************
                If Right(TblConsPedido("Cfop"), 3) = "929" Then
                    VrOutrasSt5102 = 0
                    VrOutrasSt5405 = 0
                    VrOutrasSt5409 = 0
                    VrIcmsIsento = 0
                    Fases = 1
                End If
                '****************************************************************************************************************
                For Fase = 1 To Fases
                    Print #1, "R1";                                                                                                  '001/002 COD.Registro
                    Print #1, Format(TblConsPedido("DataMovimento"), "DDMM");                                                        '003/006 DATA DOCUMENTO(DDMM)
                    Print #1, Format(TblConsPedido("DataPedido"), "DDMM");                                                           '007/010 DATA ENTRADA (DDMM)
                    Print #1, String(2, " ");                                                                                        '011/012 FILLER
                    Print #1, "NF ";                                                                                                 '013/015 ESPECIE DOCUMENTO
                    Print #1, MRightSt(TblConsPedido("Serie"), 3);                                                                   '016/018 SERIE DOCUMENTO
                    Print #1, MLeftSt(TblConsPedido("Nota"), 6);                                                                     '019/024 NUMERO DOCUMENTO
                    Print #1, String(6, "0");                                                                                        '025/030 ZEROS
                    If Fase = 1 Then
                       Print #1, MRightSt(TblConsPedido("Cfop"), 5);                                                                 '031/035 CFOP
                    Else
                       If VrOutrasSt5405 <> 0 Then
                          Print #1, " 5405";
                       Else
                          Print #1, " 5409";
                       End If
                    End If
                    If Right(TblConsPedido("Cfop"), 3) = "929" Then
                       Print #1, MFormat(0, "############");                                                                         '036/047 VR.TOTAL DA NOTA
                    Else
                       If Fase = 1 Then
                          Print #1, MFormat((TblConsPedido("ValorContabil") - VrOutrasSt5102 - VrOutrasSt5405 - VrOutrasSt5409) * 100, "############");
                       Else
                          Print #1, MFormat((VrOutrasSt5405 + VrOutrasSt5409) * 100, "############");
                       End If
                    End If
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaPedidoFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(7)
                    Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsPedidoFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '048/059 ICMSBASE
                        Print #1, MFormat(70000, "######");                                                                          '060/065 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '066/077 Imposto
                        Print #1, MFormat(0, "############");                                                                        '078/089 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '090/101 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsBase") * 100, "############");                                   '048/059 ICMSBASE
                        Print #1, MFormat(TblConsPedidoFiscais("Aliquota") * 10000, "######");                                       '060/065 ALIQUOTA
                        Imposto = Round(TblConsPedidoFiscais("IcmsBase") * TblConsPedidoFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '066/077 Imposto
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsIsento") * 100, "############");                                 '078/089 ICMSIsento
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsOutras") * 100, "############");                                 '090/101 ICMSOutras
                    End If
                    Set TblConsPedidoFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaPedidoFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(12)
                    Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsPedidoFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '102/113 ICMSBASE
                        Print #1, MFormat(120000, "######");                                                                         '114/119 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '120/131 Imposto
                        Print #1, MFormat(0, "############");                                                                        '132/143 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '144/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsBase") * 100, "############");                                   '102/113 ICMSBASE
                        Print #1, MFormat(TblConsPedidoFiscais("Aliquota") * 10000, "######");                                       '114/119 ALIQUOTA
                        Imposto = Round(TblConsPedidoFiscais("IcmsBase") * TblConsPedidoFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '120/131 Imposto
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsIsento") * 100, "############");                                 '132/143 ICMSIsento
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsOutras") * 100, "############");                                 '144/155 ICMSOutras
                    End If
                    Set TblConsPedidoFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaPedidoFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(18)
                    Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsPedidoFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '156/167 ICMSBASE
                        Print #1, MFormat(180000, "######");                                                                         '168/173 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '174/185 Imposto
                        Print #1, MFormat(0, "############");                                                                        '186/197 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '198/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsBase") * 100, "############");                                   '156/167 ICMSBASE
                        Print #1, MFormat(TblConsPedidoFiscais("Aliquota") * 10000, "######");                                       '168/173 ALIQUOTA
                        Imposto = Round(TblConsPedidoFiscais("IcmsBase") * TblConsPedidoFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '168/173 Imposto
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsIsento") * 100, "############");                                 '186/197 ICMSIsento
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsOutras") * 100, "############");                                 '198/209 ICMSOutras
                    End If
                    Set TblConsPedidoFiscais = Nothing
                    Set TblConsPedidoFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaPedidoFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(25)
                    Set TblConsPedidoFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsPedidoFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '210/221 ICMSBASE
                        Print #1, MFormat(250000, "######");                                                                         '222/227 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '228/239 Imposto
                        Print #1, MFormat(0, "############");                                                                        '240/251 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '252/263 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsBase") * 100, "############");                                   '210/221 ICMSBASE
                        Print #1, MFormat(TblConsPedidoFiscais("Aliquota") * 10000, "######");                                       '222/227 ALIQUOTA
                        Imposto = Round(TblConsPedidoFiscais("IcmsBase") * TblConsPedidoFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '228/251 Imposto
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsIsento") * 100, "############");                                 '240/251 ICMSIsento
                        Print #1, MFormat(TblConsPedidoFiscais("IcmsOutras") * 100, "############");                                 '252/263 ICMSOutras
                    End If
                    Set TblConsPedidoFiscais = Nothing
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    If Fase = 1 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat(VrIcmsIsento * 100, "############");                                                       '294/305 ICMSIsento
                        Print #1, MFormat(VrOutrasSt5102 * 100, "############");                                                     '306/317 ICMSOutras
                    End If
                    '****************************************************************************************************************
                    If Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat(0, "############");                                                                        '294/305 ICMSIsento
                        Print #1, MFormat((VrOutrasSt5405 + VrOutrasSt5409) * 100, "############");                                  '306/317 ICMSOutras
                    End If
                    '****************************************************************************************************************
                    If Fase = 1 Then
                        Print #1, MFormat(TblConsPedido("BaseIpi") * 100, "############");                                           '318/329 BASEIPI
                        Print #1, MFormat(TblConsPedido("Ipi") * 100, "############");                                               '330/341 VRIPI
                    Else
                        Print #1, MFormat(0, "############");                                                                        '318/329 BASEIPI
                        Print #1, MFormat(0, "############");                                                                        '330/341 VRIPI
                    End If
                    Print #1, MFormat(0, "############");                                                                            '342/353 ISENTASIPI
                    Print #1, MFormat(0, "############");                                                                            '354/365 OutrasIPI
                    Print #1, MFormat(0, "############");                                                                            '366/377 IPINÃOAPROVEITAVEL
                    Print #1, MFormat(0, "############");                                                                            '378/389 ICMSNAFONTE
                    Print #1, MFormat(TblConsPedido("IcmsSt") * 100, "############");                                                '390/401 VALORBASECALCULOST
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "############");                                                                            '402/413 VALORVISTA
                    Print #1, MFormat(0, "############");                                                                            '414/425 VALORPRAZO
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "############");                                                                            '426/437 IsentoDEPIS
                    Print #1, "0";                                                                                                   '438/438 CONTRIBUINTE
                    Print #1, "00";                                                                                                  '439/440 TIPONOTA
                    Print #1, "00";                                                                                                  '441/442 COD.CONTABILDESPESA
                    If TblConsPedido("CFOP") = 5929 Or TblConsPedido("CFOP") = 6929 Then
                        Print #1, MFormat(Mid(TblConsPedido("OBSERVACAO"), 44, 6), "##############");
                        'String(14, " ");                                                                                       '443/456 OBSERVACAO
                    Else
                        Print #1, String(14, " ");                                                                                       '443/456 OBSERVACAO
                    End If
                    '****************************************************************************************************************
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " F.NomeFat AS Razao,F.CnpjCpf AS CnpjCpf,F.IeRg AS IeRg,F.ContaContabil AS ContaContabil,C.Nome AS Cidade,C.UF AS UF" + Chr(13)
                    SQL = SQL + " FROM CadDestinatario F,Cep C" + Chr(13)
                    SQL = SQL + " WHERE F.Cep = C.Codigo" + Chr(13)
                    SQL = SQL + " AND F.Codigo = " + MSqlStr(TblConsPedido("Destinatario")) + Chr(13)
                    Set TblConsDest = AbreTabela.SqlSELECT(SQL)
                    Razao = TblConsDest("Razao")
                    CnpjCpf = TblConsDest("CnpjCpf")
                    IeRg = Replace(Replace(TblConsDest("IeRg"), ".", ""), "-", "")
                    Cidade = TblConsDest("Cidade")
                    UF = TblConsDest("UF")
                    ContaContabil = TblConsDest("ContaContabil")
                    Set TblConsDest = Nothing
                    '****************************************************************************************************************
                    Print #1, MFormat(CnpjCpf, "{##############}");                                                                  '457/470 CNPJEMITENTE
                    Print #1, MRightSt(IeRg, 16);                                                                                    '471/486 IEEMITENTE
                    Print #1, MLeftSt(Razao, 35);                                                                                    '487/521 RAZAOSOCIAL
                    Print #1, MFormat(CnpjCpf, "{##################}");                                                              '522/539 CONTACONTABILFORNECEDOR
                    Print #1, UF;                                                                                                    '540/541 UF
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "####");                                                                                    '542/545 NUM.MUNICIPIO
                    Print #1, String(50, " ");                                                                                       '546/595 BRANCO
                    Print #1, ".";                                                                                                   '596/596 PONTO
                    Print #1,
                Next Fase
                If ChkRegistro.Value = True Then Print #1, "               REGISTRO:" + TblConsPedido("Registro");
                TblConsPedido.MoveNext
            Wend
        End If
        Set TblConsPedido = Nothing
        Close
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If CkOpt(2).Value = 1 Then
        Arq = Replace(UCase(TxtArquivo), ".TXT", "_ECF.TXT")
        Open Arq For Output As #1
        '************************************************************************************************************************
        SQL = " SELECT * FROM VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Cfop <>'0000'" + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " ORDER BY Data"
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL) + 1
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEcf.EOF) Then
            TblConsEcf.MoveFirst
            While Not (TblConsEcf.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                '****************************************************************************************************************
                '****************************************************************************************************************
                'SQL = " SELECT SUM(IcmsOutras) FROM VendaEcfFiscais "  +  Chr(13)
                'SQL = SQL  +  " WHERE Registro = "  +  MSqlStr(TblConsEcf("Registro"))  +  Chr(13)
                'SQL = SQL  +  " AND   Cfop = "  +  MSqlStr("5102")  +  Chr(13)
                'SQL = SQL  +  " AND   Aliquota = "  +  MSqlNum(0)  +  Chr(13)
                'Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                'VrOutrasSt5102 = MVal(TblConsEcfFiscais(0))
                'Set TblConsEcfFiscais = Nothing
                VrOutrasSt5102 = 0
                '****************************************************************************************************************
                SQL = " SELECT SUM(IcmsOutras) FROM VendaEcfFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                SQL = SQL + " AND   Cfop = " + MSqlStr("5405") + Chr(13)
                SQL = SQL + " AND   Aliquota = " + MSqlNum(0) + Chr(13)
                Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                VrOutrasSt5405 = MVal(TblConsEcfFiscais(0))
                Set TblConsEcfFiscais = Nothing
                '****************************************************************************************************************
                SQL = " SELECT SUM(IcmsIsento) FROM VendaEcfFiscais " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                VrIcmsIsento = MVal(TblConsEcfFiscais(0))
                Set TblConsEcfFiscais = Nothing
                '****************************************************************************************************************
                SQL = " SELECT SUM(Total) FROM VendaEcfItem " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                SQL = SQL + " AND   Produto = " + MSqlStr("30009-8") + Chr(13)
                Set TblConsEcfItem = AbreTabela.SqlSELECT(SQL)
                VrIss = MVal(TblConsEcfItem(0))
                Set TblConsEcfItem = Nothing
                '****************************************************************************************************************
                '****************************************************************************************************************
                '****************************************************************************************************************
                Fases = 1: If VrOutrasSt5405 <> 0 Then Fases = 2
                '****************************************************************************************************************
                For Fase = 1 To Fases
                    Print #1, "R1";                                                                                                  '001/002 COD.Registro
                    Print #1, Format(TblConsEcf("Data"), "DDMM");                                                                    '003/006 DATA DOCUMENTO(DDMM)
                    Print #1, Format(TblConsEcf("Data"), "DDMM");                                                                    '007/010 DATA ENTRADA (DDMM)
                    Print #1, String(2, " ");                                                                                        '011/012 FILLER
                    Print #1, "ECF";                                                                                                 '013/015 ESPECIE DOCUMENTO
                    Print #1, MRightSt(CStr(MVal(TblConsEcf("Ecf"))), 3);                                                            '016/018 NUMERO DA ECF
                    Print #1, MLeftSt(TblConsEcf("Inicial"), 6);                                                                     '019/024 NUMERO INICIAL
                    Print #1, MLeftSt(TblConsEcf("Final"), 6);                                                                       '025/030 NUMERO FINAL
                    If Fase = 1 Then
                       Print #1, " 5102";                                                                                            '031/035 CFOP
                    Else
                       Print #1, " 5405";
                    End If
                    If Fase = 1 Then
                      'Print #1, MFormat((TblConsEcf("ValorContabil")  +  TblConsEcf("Cancelado") - VrOutrasSt5102 - VrOutrasSt5405) * 100, "############");   '036/047 VR.TOTAL DA NOTA
                       A = MFormat((TblConsEcf("ValorContabil") - VrOutrasSt5405 + VrIss) * 100, "############")
                       Print #1, MFormat((TblConsEcf("ValorContabil") - VrOutrasSt5405) * 100, "############");                      '036/047 VR.TOTAL DA NOTA
                    Else
                       Print #1, MFormat(VrOutrasSt5405 * 100, "############");
                    End If
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaEcfFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(7)
                    Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsEcfFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '048/059 ICMSBASE
                        Print #1, MFormat(70000, "######");                                                                          '060/065 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '066/077 Imposto
                        Print #1, MFormat(0, "############");                                                                        '078/089 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '090/101 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsEcfFiscais("IcmsBase") * 100, "############");                                      '048/059 ICMSBASE
                        Print #1, MFormat(TblConsEcfFiscais("Aliquota") * 10000, "######");                                          '060/065 ALIQUOTA
                        Imposto = Round(TblConsEcfFiscais("IcmsBase") * TblConsEcfFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '066/077 Imposto
                        Print #1, MFormat(TblConsEcfFiscais("IcmsIsento") * 100, "############");                                    '078/089 ICMSIsento
                        Print #1, MFormat(TblConsEcfFiscais("IcmsOutras") * 100, "############");                                    '090/101 ICMSOutras
                    End If
                    Set TblConsEcfFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaEcfFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(12)
                    Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsEcfFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '102/113 ICMSBASE
                        Print #1, MFormat(120000, "######");                                                                         '114/119 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '120/131 Imposto
                        Print #1, MFormat(0, "############");                                                                        '132/143 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '144/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsEcfFiscais("IcmsBase") * 100, "############");                                      '102/113 ICMSBASE
                        Print #1, MFormat(TblConsEcfFiscais("Aliquota") * 10000, "######");                                          '114/119 ALIQUOTA
                        Imposto = Round(TblConsEcfFiscais("IcmsBase") * TblConsEcfFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '120/131 Imposto
                        Print #1, MFormat(TblConsEcfFiscais("IcmsIsento") * 100, "############");                                    '132/143 ICMSIsento
                        Print #1, MFormat(TblConsEcfFiscais("IcmsOutras") * 100, "############");                                    '144/155 ICMSOutras
                    End If
                    Set TblConsEcfFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaEcfFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(18)
                    Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsEcfFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '156/167 ICMSBASE
                        Print #1, MFormat(180000, "######");                                                                         '168/173 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '174/185 Imposto
                        Print #1, MFormat(0, "############");                                                                        '186/197 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '198/155 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsEcfFiscais("IcmsBase") * 100, "############");                                      '156/167 ICMSBASE
                        Print #1, MFormat(TblConsEcfFiscais("Aliquota") * 10000, "######");                                          '168/173 ALIQUOTA
                        Imposto = Round(TblConsEcfFiscais("IcmsBase") * TblConsEcfFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '168/173 Imposto
                        Print #1, MFormat(TblConsEcfFiscais("IcmsIsento") * 100, "############");                                    '186/197 ICMSIsento
                        Print #1, MFormat(TblConsEcfFiscais("IcmsOutras") * 100, "############");                                    '198/209 ICMSOutras
                    End If
                    Set TblConsEcfFiscais = Nothing
                    Set TblConsEcfFiscais = Nothing
                    '****************************************************************************************************************
                    SQL = " SELECT MAX(Aliquota) AS Aliquota,SUM(IcmsBase) AS IcmsBase,SUM(IcmsIsento) AS IcmsIsento,SUM(IcmsOutras) AS IcmsOutras  FROM VendaEcfFiscais " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
                    SQL = SQL + " AND   Aliquota = " + MSqlNum(25)
                    Set TblConsEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If TblConsEcfFiscais.EOF Or Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '210/221 ICMSBASE
                        Print #1, MFormat(250000, "######");                                                                         '222/227 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '228/239 Imposto
                        Print #1, MFormat(0, "############");                                                                        '240/251 ICMSIsento
                        Print #1, MFormat(0, "############");                                                                        '252/263 ICMSOutras
                    Else
                        Print #1, MFormat(TblConsEcfFiscais("IcmsBase") * 100, "############");                                      '210/221 ICMSBASE
                        Print #1, MFormat(TblConsEcfFiscais("Aliquota") * 10000, "######");                                          '222/227 ALIQUOTA
                        Imposto = Round(TblConsEcfFiscais("IcmsBase") * TblConsEcfFiscais("Aliquota") / 100, 2)
                        Print #1, MFormat(Imposto * 100, "############");                                                            '228/251 Imposto
                        Print #1, MFormat(TblConsEcfFiscais("IcmsIsento") * 100, "############");                                    '240/251 ICMSIsento
                        Print #1, MFormat(TblConsEcfFiscais("IcmsOutras") * 100, "############");                                    '252/263 ICMSOutras
                    End If
                    Set TblConsEcfFiscais = Nothing
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    '****************************************************************************************************************
                    If Fase = 1 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat((VrIcmsIsento + VrIss) * 100, "############");                                             '294/305 ICMSIsento
                        Print #1, MFormat(VrOutrasSt5102 * 100, "############");                                                     '306/317 ICMSOutras
                    End If
                    '****************************************************************************************************************
                    If Fase = 2 Then
                        Print #1, MFormat(0, "############");                                                                        '264/275 ICMSBASE
                        Print #1, MFormat(0, "######");                                                                              '276/281 ALIQUOTA
                        Print #1, MFormat(0, "############");                                                                        '282/293 Imposto
                        Print #1, MFormat(0, "############");                                                                        '294/305 ICMSIsento
                        Print #1, MFormat(VrOutrasSt5405 * 100, "############");                                                     '306/317 ICMSOutras
                    End If
                    '****************************************************************************************************************
                    Print #1, MFormat(0, "############");                                                                            '318/329 BASEIPI
                    Print #1, MFormat(0, "############");                                                                            '330/341 VRIPI
                    Print #1, MFormat(0, "############");                                                                            '342/353 ISENTASIPI
                    Print #1, MFormat(0, "############");                                                                            '354/365 OutrasIPI
                    Print #1, MFormat(0, "############");                                                                            '366/377 IPINÃOAPROVEITAVEL
                    Print #1, MFormat(0, "############");                                                                            '378/389 ICMSNAFONTE
                    Print #1, MFormat(TblConsEcf("IcmsSt") * 100, "############");                                                   '390/401 VALORBASECALCULOST
                    '****************************************************************************************************************
                     Print #1, MFormat(0, "############");                                                                           '402/413 VALORVISTA
                     Print #1, MFormat(0, "############");                                                                           '414/425 VALORPRAZO
                     '****************************************************************************************************************
                     Print #1, MFormat(0, "############");                                                                           '426/437 IsentoDEPIS
                     Print #1, "0";                                                                                                  '438/438 CONTRIBUINTE
                     Print #1, "00";                                                                                                 '439/440 TIPONOTA
                     Print #1, "00";                                                                                                 '441/442 COD.CONTABILDESPESA
                     Print #1, String(97, " ");                                                                                      '443/539 BRANCOS
                     Print #1, EmpresaUF;                                                                                            '540/541 UF
                     '****************************************************************************************************************
                     Print #1, MFormat(0, "####");                                                                                   '542/553 NUM.MUNICIPIO
                     Print #1, String(50, " ");                                                                                      '554/595 BRANCO
                     Print #1, ".";                                                                                                  '596/596 PONTO
                     Print #1,
                Next Fase
                If ChkRegistro.Value = True Then Print #1, "               REGISTRO:" + TblConsPedido("Registro");
                TblConsEcf.MoveNext
            Wend
        End If
        Set TblConsEcf = Nothing
        Close
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CkOpt(0).Value = 0
    CkOpt(1).Value = 0
    CkOpt(2).Value = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CkOpt_Click(Index As Integer)
    If CkOpt(0).Value = 0 And CkOpt(1).Value = 0 And CkOpt(2).Value = 0 Then
       CmdUnificar.Visible = True
       CmdImpOk.Visible = False
    Else
       CmdUnificar.Visible = False
       CmdImpOk.Visible = True
    End If
End Sub
Private Sub CmdUnificar_Click()
    ArqBase = TxtArquivo
    Open ArqBase For Output As #1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arq = Replace(UCase(TxtArquivo), ".TXT", "_ENT.TXT")
    If ArquivExiste(Arq) Then
        Open Arq For Input As #2
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = FileLen(Arq)
        Termometro.Visible = True
        Termometro.FillColor = &HFF0000
        While Not (EOF(2))
            Line Input #2, WW
            Termometro.Value = Termometro.Value + Len(WW)
            Print #1, WW
       Wend
    End If
    Close #2
    '****************************************************************************************************************************
    Arq = Replace(UCase(TxtArquivo), ".TXT", "_ECF.TXT")
    If ArquivExiste(Arq) Then
        Open Arq For Input As #2
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = FileLen(Arq)
        Termometro.Visible = True
        Termometro.FillColor = &H8000&
        While Not (EOF(2))
            Line Input #2, WW
            Termometro.Value = Termometro.Value + Len(WW)
            Print #1, WW
       Wend
    End If
    Close #2
    '****************************************************************************************************************************
    Arq = Replace(UCase(TxtArquivo), ".TXT", "_SAI.TXT")
    If ArquivExiste(Arq) Then
        Open Arq For Input As #2
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = FileLen(Arq)
        Termometro.Visible = True
        Termometro.FillColor = &HFF&
        While Not (EOF(2))
            Line Input #2, WW
            Termometro.Value = Termometro.Value + Len(WW)
            Print #1, WW
       Wend
    End If
    Close #2
    '************************************************************************************************************************
    Close
    Termometro.Visible = False
    '************************************************************************************************************************
    RetVal = Shell("Notepad.Exe " + ArqBase, vbMaximizedFocus)
    '************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
