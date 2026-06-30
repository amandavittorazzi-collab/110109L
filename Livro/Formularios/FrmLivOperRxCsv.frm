VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOperRxCsv 
   Caption         =   "Exportação Base Fiscal para o Excel"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmLivOperRxCsv.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6375
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11385
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   345
         Left            =   195
         Top             =   4680
         Visible         =   0   'False
         Width           =   10725
         _ExtentX        =   18918
         _ExtentY        =   609
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   32768
         Picture         =   "FrmLivOperRxCsv.frx":2B65C
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   2
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   6000
         Picture         =   "FrmLivOperRxCsv.frx":2B678
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5400
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   200
         Picture         =   "FrmLivOperRxCsv.frx":2B982
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5430
         Width           =   5000
      End
      Begin VB.Frame Frame1 
         Height          =   2775
         Left            =   210
         TabIndex        =   1
         Top             =   510
         Width           =   7455
         Begin VB.CheckBox ChkSaidasEcf 
            Caption         =   "Saídas Pdv (Ecf/Sat)"
            Height          =   210
            Left            =   4800
            TabIndex        =   4
            Top             =   400
            Width           =   2055
         End
         Begin VB.CheckBox ChkSaidasPedidos 
            Caption         =   "Saídas Pedidos"
            Height          =   210
            Left            =   2550
            TabIndex        =   3
            Top             =   400
            Width           =   1755
         End
         Begin VB.CheckBox ChkEntradas 
            Caption         =   "Entradas"
            Height          =   210
            Left            =   480
            TabIndex        =   2
            Top             =   400
            Width           =   1755
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   4515
            MaxLength       =   30
            TabIndex        =   8
            Top             =   1900
            Width           =   1080
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2940
            MaxLength       =   30
            TabIndex        =   6
            Top             =   1900
            Width           =   1080
         End
         Begin VB.Label Label1 
            Caption         =   "A"
            Height          =   195
            Left            =   4170
            TabIndex        =   7
            Top             =   1900
            Width           =   225
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Período :"
            Height          =   210
            Left            =   1815
            TabIndex        =   5
            Top             =   1900
            Width           =   630
         End
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2565
         Index           =   1
         Left            =   7920
         Picture         =   "FrmLivOperRxCsv.frx":56FDE
         Stretch         =   -1  'True
         Top             =   660
         Width           =   2925
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   540
         Left            =   4000
         TabIndex        =   11
         Top             =   4000
         Width           =   165
      End
   End
End
Attribute VB_Name = "FrmLivOperRxCsv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    TxtDatMin = MDataPri(TblWorkEmp("Data"))
    TxtDatMax = MDataUlt(TblWorkEmp("Data"))
    Me.Show: DoEvents
    TxtDatMin.SetFocus
End Sub
Private Sub TxtDatMin_GotFocus()
    If (TxtDatMin = "" Or Val(TxtDatMin) = 0) Then
        TxtDatMin = CStr(TblWorkEmp("Data"))
    End If
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    TxtDatMin.BackColor = &H80000016
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDatMin_LostFocus()
    TxtDatMin.BackColor = &H80000005
    If Len(TxtDatMin) <> 0 Then
        Set Foco = Me.TxtDatMin
        TxtDatMin = MFormat(TxtDatMin, "##/##/####")
    End If
End Sub
Private Sub TxtDatMax_GotFocus()
    If (TxtDatMax = "" Or Val(TxtDatMax) = 0) Then
        TxtDatMax = CStr(TblWorkEmp("Data"))
    End If
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    TxtDatMax.BackColor = &H80000016
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDatMax_LostFocus()
    TxtDatMax.BackColor = &H80000005
    If Len(TxtDatMax) <> 0 Then
        Set Foco = Me.TxtDatMax
        TxtDatMax = MFormat(TxtDatMax, "##/##/####")
    End If
End Sub
Private Sub CmdImpOk_Click()
    '****************************************************************************************************************************
    If ChkEntradas.Value = 0 And ChkSaidasPedidos.Value = 0 And ChkSaidasEcf.Value = 0 Then Exit Sub
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    If ChkEntradas.Value = 1 Then GeraEntradas
    If ChkSaidasPedidos.Value = 1 Then GeraPedidos
    If ChkSaidasEcf.Value = 1 Then GeraEcf
    '****************************************************************************************************************************
    CmdImpOk.Enabled = True
    CmdImpCancel.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub GeraEntradas()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   G.Registro IN(SELECT Registro FROM EstGemsFiscais)" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie IN(SELECT Codigo FROM CobDocTipo WHERE Fiscal =" + MSqlStr("X") + ")"
    SQL = SQL + " AND   G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + ")"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmp  AS SELECT * FROM LivEntrada WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     EstGems.ValorContabil AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "     EstGems.Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Aliquota," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito AS Contabil," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsImposto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiImposto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop," + Chr(13)
    SQL = SQL + "     Decode(EstGems.GnreValor,0,' ','X')AS Gnre," + Chr(13)
    SQL = SQL + "     EstGems.GnreData," + Chr(13)
    SQL = SQL + "     EstGems.GnreValor," + Chr(13)
    SQL = SQL + "     EstGems.GareValor," + Chr(13)
    SQL = SQL + "     EstGems.ObservacaoFiscal AS Observacao," + Chr(13)
    SQL = SQL + "     Estgems.InfComplementar AS Informacao," + Chr(13)
    SQL = SQL + "     Estgems.SituacaoDocfiscal" + Chr(13)
    SQL = SQL + "     FROM EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + "     WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + "     AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND Estgems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Estgems.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND EstGems.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN(SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + ")"
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    SQL = SQL + " AND Estgems.SituacaoDocFiscal NOT IN('02','04')" + Chr(13)
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     0 AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     0 AS BaseIcms," + Chr(13)
    SQL = SQL + "     0 AS Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     0 AS Aliquota," + Chr(13)
    SQL = SQL + "     0 AS Contabil," + Chr(13)
    SQL = SQL + "     0 AS IcmsBase," + Chr(13)
    SQL = SQL + "     0 AS IcmsImposto," + Chr(13)
    SQL = SQL + "     0 AS IcmsSt," + Chr(13)
    SQL = SQL + "     0 AS IcmsIsento," + Chr(13)
    SQL = SQL + "     0 AS IcmsOutras," + Chr(13)
    SQL = SQL + "     0 AS IpiBase," + Chr(13)
    SQL = SQL + "     0 AS IpiCredito," + Chr(13)
    SQL = SQL + "     0 AS IpiImposto," + Chr(13)
    SQL = SQL + "     0 AS IpiIsento," + Chr(13)
    SQL = SQL + "     0 AS IpiOutras," + Chr(13)
    SQL = SQL + "     0 AS IpiCredito," + Chr(13)
    SQL = SQL + "     Estgems.TipoMovimento," + Chr(13)
    SQL = SQL + "     '0000' AS Decreto," + Chr(13)
    SQL = SQL + "     EstGems.Cfop," + Chr(13)
    SQL = SQL + "     Decode(EstGems.GnreValor,0,' ','X')AS Gnre," + Chr(13)
    SQL = SQL + "     EstGems.GnreData," + Chr(13)
    SQL = SQL + "     EstGems.GnreValor," + Chr(13)
    SQL = SQL + "     EstGems.GareValor," + Chr(13)
    SQL = SQL + "     EstGems.ObservacaoFiscal AS Observacao," + Chr(13)
    SQL = SQL + "     Estgems.InfComplementar AS Informacao," + Chr(13)
    SQL = SQL + "     Estgems.SituacaoDocfiscal" + Chr(13)
    SQL = SQL + "     FROM EstGems," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + "     WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + "     AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND Estgems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Estgems.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND EstGems.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN(SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms ='X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop < '5000'" + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento = CADTIPOMOVIMENTO.CODIGO" + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    SQL = SQL + " AND Estgems.situacaoDocFiscal IN('02','04')" + Chr(13)
    SQL = SQL + " ORDER BY Data,Registro " + Chr(13)
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsEstgems.EOF) Then
        TblConsEstgems.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsEstgems.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = "Analisando  Registro  GEMS : " + TblConsEstgems("Registro") + "..."
            '********************************************************************************************************************
            If (TblConsEstgems("Contabil") <> 0 Or TblConsEstgems("IcmsImposto") <> 0) Or TblConsEstgems("SituacaoDocfiscal") = "04" Then
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaTmp(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " Usuario," + Chr(13)
                SQL = SQL + " RegFiscal," + Chr(13)
                SQL = SQL + " DataEntrada," + Chr(13)
                SQL = SQL + " DataEmissao," + Chr(13)
                SQL = SQL + " Especie," + Chr(13)
                SQL = SQL + " Numeracao," + Chr(13)
                SQL = SQL + " Serie," + Chr(13)
                SQL = SQL + " Fornecedor," + Chr(13)
                SQL = SQL + " TipoMovimento," + Chr(13)
                SQL = SQL + " Decreto," + Chr(13)
                SQL = SQL + " Gnre," + Chr(13)
                SQL = SQL + " GnreData," + Chr(13)
                SQL = SQL + " GnreValor," + Chr(13)
                SQL = SQL + " GareValor," + Chr(13)
                SQL = SQL + " NaturezaDip," + Chr(13)
                SQL = SQL + " Cfop," + Chr(13)
                SQL = SQL + " Ciopi," + Chr(13)
                SQL = SQL + " Referencia," + Chr(13)
                SQL = SQL + " UF," + Chr(13)
                SQL = SQL + " ValorContabil," + Chr(13)
                SQL = SQL + " PautaFiscal," + Chr(13)
                SQL = SQL + " IcmsOperacao," + Chr(13)
                SQL = SQL + " IcmsOperacao1," + Chr(13)
                SQL = SQL + " IcmsOperacao2," + Chr(13)
                SQL = SQL + " IcmsOperacao3," + Chr(13)
                SQL = SQL + " TipoTributacaoIcms," + Chr(13)
                SQL = SQL + " BaseCalculoIcms," + Chr(13)
                SQL = SQL + " AliquotaIcms," + Chr(13)
                SQL = SQL + " ImpostoIcms," + Chr(13)
                SQL = SQL + " IsentasIcms," + Chr(13)
                SQL = SQL + " OutrasIcms," + Chr(13)
                SQL = SQL + " IcmsST," + Chr(13)
                SQL = SQL + " Complemento," + Chr(13)
                SQL = SQL + " IpiOperacao," + Chr(13)
                SQL = SQL + " IpiOperacao1," + Chr(13)
                SQL = SQL + " IpiOperacao2," + Chr(13)
                SQL = SQL + " IpiOperacao3," + Chr(13)
                SQL = SQL + " TipoTributacaoIpi," + Chr(13)
                SQL = SQL + " BaseCalculoIpi," + Chr(13)
                SQL = SQL + " AliquotaIpi," + Chr(13)
                SQL = SQL + " ImpostoIpi," + Chr(13)
                SQL = SQL + " IsentasIpi," + Chr(13)
                SQL = SQL + " OutrasIpi," + Chr(13)
                SQL = SQL + " Observacao)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + "," + Chr(13)                                                                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                            'Empresa
                SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + "," + Chr(13)                                                         'Usuario
                SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + "," + Chr(13)                                                                      'Regfiscal
                MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
                SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                'Dataentrada
                MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
                SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                'Dataemissao
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + "," + Chr(13)                                                               'Especie
                SQL = SQL + MSqlStr(TblConsEstgems("Documento")) + "," + Chr(13)                                                                      'Numeracao
                If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                    SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + "," + Chr(13)                                                             'Serie
                Else
                    SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                                          'Serie
                End If
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + "," + Chr(13)                                                              'Fornecedor
                SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + "," + Chr(13)                                                                  'Tipomovimento
                SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + "," + Chr(13)                                                                        'Decreto
                SQL = SQL + MSqlStr(MNull(TblConsEstgems("Gnre"))) + "," + Chr(13)                                                                    'Gnre
                SQL = SQL + MsqlDat(MNull(TblConsEstgems("GnreData"))) + "," + Chr(13)                                                                'Gnredata
                SQL = SQL + MSqlNum(MNull(TblConsEstgems("GnreValor"))) + "," + Chr(13)                                                               'Gnrevalor
                SQL = SQL + MSqlNum(MNull(TblConsEstgems("GareValor"))) + "," + Chr(13)                                                               'Garevalor
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'Naturezadip
                SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + "," + Chr(13)                                                                           'Cfop
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'Referencia
                SQL = SQL + MSqlStr(TblConsEstgems("UF")) + "," + Chr(13)                                                                             'Uf
                '****************************************************************************************************************
                If TblConsEstgems("PautaFiscal") <> 0 And TblConsEstgems("BaseIcms") <> 0 Then
                    Pauta = TblConsEstgems("PautaFiscal") - TblConsEstgems("BaseIcms")
                Else
                    Pauta = 0
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta) + "," + Chr(13)                                                               'Valorcontabil
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + "," + Chr(13)                                                                    'Pautafiscal
                '****************************************************************************************************************
                TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
                SQL = SQL + MSqlNum(TotOperacao) + "," + Chr(13)                                                                                      'Icmsoperacao
                If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                    Tip = "3"
                End If
                If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
                    Tip = "2"
                End If
                If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
                    Tip = "1"
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + "," + Chr(13)                                                               'Icmsoperacao1
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + "," + Chr(13)                                                                     'Icmsoperacao2
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + "," + Chr(13)                                                                     'Icmsoperacao3
                SQL = SQL + MSqlStr(Tip) + "," + Chr(13)                                                                                              'Tipotributacaoicms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + "," + Chr(13)                                                               'Basecalculoicms
                SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + "," + Chr(13)                                                                       'Aliquotaicms
                Imposto = MVal(TblConsEstgems("IcmsImposto"))
                If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
                If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("Icms")
                SQL = SQL + MSqlNum(Imposto) + "," + Chr(13)                                                                                          'Impostoicms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + "," + Chr(13)                                                                     'Isentasicms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + "," + Chr(13)                                                                     'Outrasicms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + "," + Chr(13)                                                                         'Icmsst
                Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsEstgems("IcmsOutras"))
                SQL = SQL + MSqlNum(Complemento) + "," + Chr(13)                                                                                      'Complemento
                TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
                SQL = SQL + MSqlNum(TotOperacao) + "," + Chr(13)                                                                                      'Ipioperacao
                If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                    Tip = "3"
                End If
                If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
                    Tip = "2"
                End If
                If MVal(TblConsEstgems("IpiBase")) <> 0 Then
                    Tip = "1"
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + "," + Chr(13)                                                                        'Ipioperacao1
                SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + "," + Chr(13)                                                                      'Ipioperacao2
                SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + "," + Chr(13)                                                                      'Ipioperacao3
                SQL = SQL + MSqlStr(Tip) + "," + Chr(13)                                                                                              'Tipotributacaoipi
                SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + "," + Chr(13)                                                                        'Basecalculoipi
                If TblConsEstgems("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsEstgems("IpiCredito") / TblConsEstgems("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + "," + Chr(13)                                                                                      'Aliquotaipi
                If IntegracaoTerceiros = False Then
                    SQL = SQL + MSqlNum(TblConsEstgems("IpiImposto")) + "," + Chr(13)                                                                 'Impostoipi
                Else
                    SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + "," + Chr(13)                                                                 'Impostoipi
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + "," + Chr(13)                                                                      'Isentasipi
                SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + "," + Chr(13)                                                                      'Outrasipi
                If PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "02" Then
                    SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ")"                                                                                'Observacao
                ElseIf PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "04" Then
                    SQL = SQL + MSqlStr("NOTA FISCAL DENEGADA") + ")"                                                                                 'Observacao
                ElseIf PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "08" Then
                    SQL = SQL + MSqlStr(MNull(TblConsEstgems("Informacao"))) + ")"                                                                    'Observacao
                Else
                    SQL = SQL + MSqlStr(MNull(TblConsEstgems("Observacao"))) + ")"                                                                'Observacao
                End If
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsEstgems.MoveNext
        Wend
    Else
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM cadfornecedor" + Chr(13)
        SQL = SQL + " WHERE cnpjcpf IN(SELECT Cnpj FROM cadempresa WHERE codigo = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Fornecedor = TblCons("Codigo")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaTmp(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Usuario," + Chr(13)
        SQL = SQL + " RegFiscal," + Chr(13)
        SQL = SQL + " DataEntrada," + Chr(13)
        SQL = SQL + " DataEmissao," + Chr(13)
        SQL = SQL + " Especie," + Chr(13)
        SQL = SQL + " Numeracao," + Chr(13)
        SQL = SQL + " Serie," + Chr(13)
        SQL = SQL + " Fornecedor)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr("00000000") + "," + Chr(13)                                                                                               'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                    'Empresa
        SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + "," + Chr(13)                                                                 'Usuario
        SQL = SQL + MSqlStr("00000000") + "," + Chr(13)                                                                                               'Regfiscal
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                       'Dataentrada
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                       'Dataemissao
        SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                                                     'Especie
        SQL = SQL + MSqlStr("000000") + "," + Chr(13)                                                                                                 'Numeracao
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                                                      'Serie
        SQL = SQL + MSqlStr(Fornecedor) + ")" + Chr(13)                                                                                               'Fornecedor
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmp  ADD (Fecp   NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmp  ADD (FecpSt NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEntradaTmp R SET" + Chr(13)
    SQL = SQL + " (Fecp,FecpSt) = (SELECT SUM(NVL(I.Fecp,0)),SUM(NVL(I.FecpSt,0))" + Chr(13)
    SQL = SQL + "                  FROM EstGemsItem I" + Chr(13)
    SQL = SQL + "                  WHERE R.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "               FROM EstGemsItem I" + Chr(13)
    SQL = SQL + "               WHERE R.Registro = I.Registro" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '********************************************************************************************************************
    Arq = "C:\Linner\Entradas_" + TblWorkEmp("Empresa") + "_" + Format(TblWorkEmp("Data"), "MMYYYY") + ".Csv"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, "Registro"; ";";
    Print #1, "Empresa"; ";";
    Print #1, "Usuario"; ";";
    Print #1, "RegFiscal"; ";";
    Print #1, "DataEntrada"; ";";
    Print #1, "DataEmissao"; ";";
    Print #1, "Especie"; ";";
    Print #1, "Numeracao"; ";";
    Print #1, "Serie"; ";";
    Print #1, "Fornecedor"; ";";
    Print #1, "TipoMovimento"; ";";
    Print #1, "Decreto"; ";";
    Print #1, "Gnre"; ";";
    Print #1, "GnreData"; ";";
    Print #1, "GnreValor"; ";";
    Print #1, "GareValor"; ";";
    Print #1, "NaturezaDip"; ";";
    Print #1, "Cfop"; ";";
    Print #1, "Ciopi"; ";";
    Print #1, "Referencia"; ";";
    Print #1, "UF"; ";";
    Print #1, "ValorContabil"; ";";
    Print #1, "PautaFiscal"; ";";
    Print #1, "IcmsOperacao"; ";";
    Print #1, "IcmsOperacao1"; ";";
    Print #1, "IcmsOperacao2"; ";";
    Print #1, "IcmsOperacao3"; ";";
    Print #1, "TipoTributacaoIcms"; ";";
    Print #1, "BaseCalculoIcms"; ";";
    Print #1, "AliquotaIcms"; ";";
    Print #1, "ImpostoIcms"; ";";
    Print #1, "IsentasIcms"; ";";
    Print #1, "OutrasIcms"; ";";
    Print #1, "IcmsST"; ";";
    Print #1, "Complemento"; ";";
    Print #1, "IpiOperacao"; ";";
    Print #1, "IpiOperacao1"; ";";
    Print #1, "IpiOperacao2"; ";";
    Print #1, "IpiOperacao3"; ";";
    Print #1, "TipoTributacaoIpi"; ";";
    Print #1, "BaseCalculoIpi"; ";";
    Print #1, "AliquotaIpi"; ";";
    Print #1, "ImpostoIpi"; ";";
    Print #1, "IsentasIpi"; ";";
    Print #1, "OutrasIpi"; ";";
    Print #1, "Observacao"
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivEntradaTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivEntradaTmp" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        '************************************************************************************************************************
        TblCons.MoveFirst
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, MSqlStr(TblCons("Registro")); ";";                                       'Registro
            Print #1, MSqlStr(TblCons("Empresa")); ";";                                        'Empresa
            Print #1, MSqlStr(TblCons("Usuario")); ";";                                        'Usuario
            Print #1, MSqlStr(TblCons("RegFiscal")); ";";                                      'RegFiscal
            Print #1, Format(TblCons("DataEntrada"), "DD/MM/YYYY"); ";";                       'DataEntrada
            Print #1, Format(TblCons("DataEmissao"), "DD/MM/YYYY"); ";";                       'DataEmissao
            Print #1, MSqlStr(TblCons("Especie")); ";";                                        'Especie
            Print #1, MSqlStr(TblCons("Numeracao")); ";";                                      'Numeracao
            Print #1, MSqlStr(TblCons("Serie")); ";";                                          'Serie
            Print #1, MSqlStr(TblCons("Fornecedor")); ";";                                     'Fornecedor
            Print #1, MSqlStr(TblCons("TipoMovimento")); ";";                                  'TipoMovimento
            Print #1, MSqlStr(TblCons("Decreto")); ";";                                        'Decreto
            Print #1, MSqlStr(TblCons("Gnre")); ";";                                           'Gnre
            Print #1, Format(TblCons("GnreData"), "DD/MM/YYYY"); ";";                          'GnreData
            Print #1, Trim(PFormat(TblCons("GnreValor"), "999999999#,##")); ";";               'GnreValor
            Print #1, Trim(PFormat(TblCons("GareValor"), "999999999#,##")); ";";               'GareValor
            Print #1, MSqlStr(TblCons("NaturezaDip")); ";";                                    'NaturezaDip
            Print #1, MSqlStr(TblCons("Cfop")); ";";                                           'Cfop
            Print #1, MSqlStr(TblCons("Ciopi")); ";";                                          'Ciopi
            Print #1, MSqlStr(TblCons("Referencia")); ";";                                     'Referencia
            Print #1, MSqlStr(TblCons("UF")); ";";                                             'UF
            Print #1, Trim(PFormat(TblCons("ValorContabil"), "999999999#,##")); ";";           'ValorContabil
            Print #1, Trim(PFormat(TblCons("PautaFiscal"), "999999999#,##")); ";";             'PautaFiscal
            Print #1, Trim(PFormat(TblCons("IcmsOperacao"), "999999999#,##")); ";";            'IcmsOperacao
            Print #1, Trim(PFormat(TblCons("IcmsOperacao1"), "999999999#,##")); ";";           'IcmsOperacao1
            Print #1, Trim(PFormat(TblCons("IcmsOperacao2"), "999999999#,##")); ";";           'IcmsOperacao2
            Print #1, Trim(PFormat(TblCons("IcmsOperacao3"), "999999999#,##")); ";";           'IcmsOperacao3
            Print #1, MSqlStr(TblCons("TipoTributacaoIcms")); ";";                             'TipoTributacaoIcms
            Print #1, Trim(PFormat(TblCons("BaseCalculoIcms"), "999999999#,##")); ";";         'BaseCalculoIcms
            Print #1, Trim(PFormat(TblCons("AliquotaIcms"), "999999999#,##")); ";";            'AliquotaIcms
            Print #1, Trim(PFormat(TblCons("ImpostoIcms"), "999999999#,##")); ";";             'ImpostoIcms
            Print #1, Trim(PFormat(TblCons("IsentasIcms"), "999999999#,##")); ";";             'IsentasIcms
            Print #1, Trim(PFormat(TblCons("OutrasIcms"), "999999999#,##")); ";";              'OutrasIcms
            Print #1, Trim(PFormat(TblCons("IcmsST"), "999999999#,##")); ";";                  'IcmsST
            Print #1, Trim(PFormat(TblCons("Complemento"), "999999999#,##")); ";";             'Complemento
            Print #1, Trim(PFormat(TblCons("IpiOperacao"), "999999999#,##")); ";";             'IpiOperacao
            Print #1, Trim(PFormat(TblCons("IpiOperacao1"), "999999999#,##")); ";";            'IpiOperacao1
            Print #1, Trim(PFormat(TblCons("IpiOperacao2"), "999999999#,##")); ";";            'IpiOperacao2
            Print #1, Trim(PFormat(TblCons("IpiOperacao3"), "999999999#,##")); ";";            'IpiOperacao3
            Print #1, MSqlStr(TblCons("TipoTributacaoIpi")); ";";                              'TipoTributacaoIpi
            Print #1, Trim(PFormat(TblCons("BaseCalculoIpi"), "999999999#,##")); ";";          'BaseCalculoIpi
            Print #1, Trim(PFormat(TblCons("AliquotaIpi"), "999999999#,##")); ";";             'AliquotaIpi
            Print #1, Trim(PFormat(TblCons("ImpostoIpi"), "999999999#,##")); ";";              'ImpostoIpi
            Print #1, Trim(PFormat(TblCons("IsentasIpi"), "999999999#,##")); ";";              'IsentasIpi
            Print #1, Trim(PFormat(TblCons("OutrasIpi"), "999999999#,##")); ";";               'OutrasIpi
            Print #1, MSqlStr(TblCons("Observacao"))                                           'Observacao
            '********************************************************************************************************************
            TblCons.MoveNext
            '********************************************************************************************************************
        Wend
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblMens = "": DoEvents
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Open "C:\Linner\X.Bat" For Output As #1
    Print #1, MChrStr(Arq)
    Print #1, "EXIT"
    Close #1
    '****************************************************************************************************************************
    RetVal = Shell("C:\Linner\X.Bat", vbHide)
    '****************************************************************************************************************************
End Sub

Private Sub GeraPedidos()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Dim VrIcmsSt                                                               As Double
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " CadDestinatario Destinatario," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedido.Cfop,2,3)IN('101','102')" + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedido.Cfop,2,3)<> '929'" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaTmp "
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaTmp   AS SELECT * FROM LivSaida WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedido.Registro," + Chr(13)
    SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
    SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
    SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
    SQL = SQL + " VendaPedido.Nota," + Chr(13)
    SQL = SQL + " VendaPedido.Serie," + Chr(13)
    SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
    SQL = SQL + " VendaPedido.Cfop," + Chr(13)
    SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000')AS Decreto," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("0") + " AS IcmsBase," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento," + Chr(13)
    SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras," + Chr(13)
    SQL = SQL + " Cep.UF AS UF  " + Chr(13)
    SQL = SQL + " FROM VendaPedido," + Chr(13)
    SQL = SQL + " CadDestinatario Destinatario," + Chr(13)
    SQL = SQL + " Cep,CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedido.Cfop,2,3)IN('101','102')" + Chr(13)
    SQL = SQL + " AND   SUBSTR(VendaPedido.Cfop,2,3)<> '929'" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " ORDER BY VendaPedido.DataPedido,VendaPedido.Registro " + Chr(13)
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaPedido.EOF) Then
        '************************************************************************************************************************
        TblConsVendaPedido.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsVendaPedido.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = "Analisando  Registro Pedidos : " + TblConsVendaPedido("Registro") + "..."
            '********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp(" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Usuario," + Chr(13)
            SQL = SQL + " RegFiscal," + Chr(13)
            SQL = SQL + " DataEmissao," + Chr(13)
            SQL = SQL + " Especie," + Chr(13)
            SQL = SQL + " NumeracaoInicial," + Chr(13)
            SQL = SQL + " NumeracaoFinal," + Chr(13)
            SQL = SQL + " Serie," + Chr(13)
            SQL = SQL + " SubSerie," + Chr(13)
            SQL = SQL + " Destinatario," + Chr(13)
            SQL = SQL + " TipoMovimento," + Chr(13)
            SQL = SQL + " Decreto," + Chr(13)
            SQL = SQL + " NaturezaDip," + Chr(13)
            SQL = SQL + " Cfop," + Chr(13)
            SQL = SQL + " Ciopi," + Chr(13)
            SQL = SQL + " Referencia," + Chr(13)
            SQL = SQL + " UF," + Chr(13)
            SQL = SQL + " ValorContabil," + Chr(13)
            SQL = SQL + " BaseCalculoIcms," + Chr(13)
            SQL = SQL + " AliquotaIcms," + Chr(13)
            SQL = SQL + " ImpostoIcms," + Chr(13)
            SQL = SQL + " IsentasIcms," + Chr(13)
            SQL = SQL + " OutrasIcms," + Chr(13)
            SQL = SQL + " IcmsST," + Chr(13)
            SQL = SQL + " Complemento," + Chr(13)
            SQL = SQL + " BaseCalculoIpi," + Chr(13)
            SQL = SQL + " AliquotaIpi," + Chr(13)
            SQL = SQL + " ImpostoIpi," + Chr(13)
            SQL = SQL + " IsentasIpi," + Chr(13)
            SQL = SQL + " OutrasIpi," + Chr(13)
            SQL = SQL + " Observacao)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + "," + Chr(13)                                                                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                'Empresa
            SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + "," + Chr(13)                                                                'Usuario
            SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + "," + Chr(13)                                                                      'Regfiscal
            MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
            SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                    'Dataemissao
            If TblConsVendaPedido("Serie") <> "CT" Then
                SQL = SQL + MSqlStr("NF") + "," + Chr(13)                                                                                             'Especie
            Else
                SQL = SQL + MSqlStr("CT") + "," + Chr(13)                                                                                             'Especie
            End If
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + "," + Chr(13)                                                                           'Numeracaoinicial
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + "," + Chr(13)                                                                           'Numeracaofinal
            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                If TblConsVendaPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + "," + Chr(13)                                                                  'Serie
                Else
                    SQL = SQL + MSqlStr("UN") + "," + Chr(13)                                                                                         'Serie
                End If
            Else
                SQL = SQL + MSqlStr("1") + "," + Chr(13)                                                                                              'Serie
            End If
            SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                                                   'Subserie
            SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + "," + Chr(13)                                                                   'Destinatario
            SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + "," + Chr(13)                                                                  'Tipomovimento
            SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + "," + Chr(13)                                                                        'Decreto
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Naturezadip
            SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + "," + Chr(13)                                                          'Cfop
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Ciopi
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Referencia
            SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + "," + Chr(13)                                                                             'Uf
            SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + "," + Chr(13)                                                                       'Valorcontabil
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + "," + Chr(13)                                                                       'Basecalculoicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + "," + Chr(13)                                                                       'Aliquotaicms
            SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + "," + Chr(13)                                             'Impostoicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + "," + Chr(13)                                                                     'Isentasicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + "," + Chr(13)                                                                     'Outrasicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + "," + Chr(13)                                                                         'Icmsst
            Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsVendaPedido("IpiCredito"))
            SQL = SQL + MSqlNum(Complemento) + "," + Chr(13)                                                                                          'Complemento
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + "," + Chr(13)                                                                        'Basecalculoipi
            If TblConsVendaPedido("IpiBase") <> 0 Then
                AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
            Else
                AliquotaIpi = 0
            End If
            SQL = SQL + MSqlNum(AliquotaIpi) + "," + Chr(13)                                                                                          'Aliquotaipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + "," + Chr(13)                                                                     'Impostoipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + "," + Chr(13)                                                                      'Isentasipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + "," + Chr(13)                                                                      'Outrasipi
            If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ")" + Chr(13)                                                                          'Observacao
            Else
                SQL = SQL + MSqlStr(" ") + ")" + Chr(13)                                                                                              'Observacao
            End If
            AbreTabela.SqlSELECT (SQL)
            TblConsVendaPedido.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
   'CFOP DIFERENTES DE 5102 E 6102
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " CadDestinatario Destinatario," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND  VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND  SUBSTR(VendaPedidoFiscais.Cfop,2,3)<> " + MSqlStr("929") + Chr(13)
    SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons(0) <> 0 Then
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0) + 1
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedido.Registro," + Chr(13)
        SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
        SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
        SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
        SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
        SQL = SQL + " VendaPedido.Nota," + Chr(13)
        SQL = SQL + " VendaPedido.Serie," + Chr(13)
        SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
        SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
        '************************************************************************************************************************
       '          DECODE PARA COMPLEMENTO DE ICMS
        '************************************************************************************************************************
        SQL = SQL + " Case" + Chr(13)
        SQL = SQL + "   When(Vendapedido.SituacaoDocFiscal = '06' AND VendapedidoFiscais.IpiCredito > 0) Then" + Chr(13)
        SQL = SQL + "     VendaPedidoFiscais.IpiCredito" + Chr(13)
        SQL = SQL + "   When(Vendapedido.SituacaoDocFiscal = '06' AND VendapedidoFiscais.IcmsImposto > 0) Then" + Chr(13)
        SQL = SQL + "     0" + Chr(13)
        SQL = SQL + "   Else" + Chr(13)
        SQL = SQL + "       VendaPedidoFiscais.IcmsBase+VendaPedidoFiscais.IcmsIsento+VendaPedidoFiscais.IcmsOutras+VendaPedidoFiscais.IpiCredito+VendaPedidoFiscais.IcmsSt" + Chr(13)
        SQL = SQL + " End As Contabil," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
        '************************************************************************************************************************
       '          DECODE PARA COMPLEMENTO DE ICMS
        '************************************************************************************************************************
        SQL = SQL + " DECODE(VendaPedido.SituacaoDocFiscal,'06',VendaPedido.Icms,VendaPedidoFiscais.IcmsImposto)As IcmsImposto," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IpiIsento," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.IpiOutras," + Chr(13)
        SQL = SQL + " Cep.UF AS UF," + Chr(13)
        SQL = SQL + " VendaPedido.Observacao AS Observacao," + Chr(13)
        SQL = SQL + " VendaPedido.InfComplementar AS InfComplementar" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais," + Chr(13)
        SQL = SQL + " CadDestinatario Destinatario," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
        SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
        SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   VendaPedido.DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
        SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   SUBSTR(VendaPedidoFiscais.Cfop,2,3)<> " + MSqlStr("929") + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " ORDER BY VendaPedido.DataPedido,VendaPedido.Registro " + Chr(13)
        Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        TblConsVendaPedido.MoveFirst
        '************************************************************************************************************************
        Ac = ""
        While Not (TblConsVendaPedido.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = "Analisando Pedidos:" + TblConsVendaPedido("Registro") + "..."
            '********************************************************************************************************************
            VrIcmsSt = 0
            '********************************************************************************************************************
            SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivSaidaTmp(" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Usuario," + Chr(13)
            SQL = SQL + " RegFiscal," + Chr(13)
            SQL = SQL + " DataEmissao," + Chr(13)
            SQL = SQL + " Especie," + Chr(13)
            SQL = SQL + " NumeracaoInicial," + Chr(13)
            SQL = SQL + " NumeracaoFinal," + Chr(13)
            SQL = SQL + " Serie," + Chr(13)
            SQL = SQL + " SubSerie," + Chr(13)
            SQL = SQL + " Destinatario," + Chr(13)
            SQL = SQL + " TipoMovimento," + Chr(13)
            SQL = SQL + " Decreto," + Chr(13)
            SQL = SQL + " NaturezaDip," + Chr(13)
            SQL = SQL + " Cfop," + Chr(13)
            SQL = SQL + " Ciopi," + Chr(13)
            SQL = SQL + " Referencia," + Chr(13)
            SQL = SQL + " UF," + Chr(13)
            SQL = SQL + " ValorContabil," + Chr(13)
            SQL = SQL + " BaseCalculoIcms," + Chr(13)
            SQL = SQL + " AliquotaIcms," + Chr(13)
            SQL = SQL + " ImpostoIcms," + Chr(13)
            SQL = SQL + " IsentasIcms," + Chr(13)
            SQL = SQL + " OutrasIcms," + Chr(13)
            SQL = SQL + " IcmsST," + Chr(13)
            SQL = SQL + " VrIcmsSt," + Chr(13)
            SQL = SQL + " Complemento," + Chr(13)
            SQL = SQL + " BaseCalculoIpi," + Chr(13)
            SQL = SQL + " AliquotaIpi," + Chr(13)
            SQL = SQL + " ImpostoIpi," + Chr(13)
            SQL = SQL + " IsentasIpi," + Chr(13)
            SQL = SQL + " OutrasIpi," + Chr(13)
            SQL = SQL + " Observacao)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + "," + Chr(13)                                                                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                'Empresa
            SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + "," + Chr(13)                                                                'Usuario
            SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + "," + Chr(13)                                                                      'Regfiscal
            MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
            SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                    'Dataemissao
            If TblConsVendaPedido("Serie") <> "CT" Then
                SQL = SQL + MSqlStr("NF") + "," + Chr(13)                                                                                             'Especie
            Else
                SQL = SQL + MSqlStr("CT") + "," + Chr(13)                                                                                             'Especie
            End If
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + "," + Chr(13)                                                                           'Numeracaoinicial
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + "," + Chr(13)                                                                           'Numeracaofinal
            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                If TblConsVendaPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + "," + Chr(13)                                                                  'Serie
                Else
                    SQL = SQL + MSqlStr("UN") + "," + Chr(13)                                                                                         'Serie
                End If
            Else
                SQL = SQL + MSqlStr("1") + "," + Chr(13)                                                                                              'Serie
            End If
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Subserie
            SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + "," + Chr(13)                                                                   'Destinatario
            SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + "," + Chr(13)                                                                  'Tipomovimento
            SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + "," + Chr(13)                                                                        'Decreto
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Naturezadip
            SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + "," + Chr(13)                                                                           'Cfop
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Ciopi
            SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                                 'Referencia
            SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + "," + Chr(13)                                                                             'Uf
            SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + "," + Chr(13)                                                                       'Valorcontabil
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + "," + Chr(13)                                                                       'Basecalculoicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + "," + Chr(13)                                                                       'Aliquotaicms
            SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + "," + Chr(13)                                             'Impostoicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + "," + Chr(13)                                                                     'Isentasicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + "," + Chr(13)                                                                     'Outrasicms
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + "," + Chr(13)                                                                         'Icmsst
            SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + "," + Chr(13)                                                                         'Vricmsst
            Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsVendaPedido("IpiCredito"))
            SQL = SQL + MSqlNum(Complemento) + "," + Chr(13)                                                                                          'Complemento
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + "," + Chr(13)                                                                        'Basecalculoipi
            If TblConsVendaPedido("IpiBase") <> 0 Then
                AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
            Else
                AliquotaIpi = 0
            End If
            SQL = SQL + MSqlNum(AliquotaIpi) + "," + Chr(13)                                                                                          'Aliquotaipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + "," + Chr(13)                                                                     'Impostoipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + "," + Chr(13)                                                                      'Isentasipi
            SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + "," + Chr(13)                                                                      'Outrasipi
            If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ")" + Chr(13)                                                                          'Observacao
            Else
                If Right(TblConsVendaPedido("Cfop"), 3) = "929" Then
                    ObsOk = ""
                    ObsTxt = Replace(TblConsVendaPedido("Observacao"), ".2o.ART.135-RICMS", "")
                    For A = 44 To Len(ObsTxt) Step 21
                        ObsTmp = Trim(Mid(ObsTxt, A, 6))
                        If Len(ObsTmp) = 6 And MVal(ObsTmp) <> 0 Then ObsOk = ObsOk + ObsTmp + " "
                    Next A
                    SQL = SQL + MSqlStr(Left(ObsOk, 255)) + ")" + Chr(13)                                                                             'Observacao
                Else
                    SQL = SQL + MSqlStr(MNull(TblConsVendaPedido("InfComplementar"))) + ")" + Chr(13)
                End If
            End If
            AbreTabela.SqlSELECT (SQL)
            TblConsVendaPedido.MoveNext
        Wend
        '****************************************************************************************************************************
        Termometro.Value = Termometro.Max
        '****************************************************************************************************************************
        Set TblConsVendaPedido = Nothing
        '****************************************************************************************************************************
    End If
        '****************************************************************************************************************************
    Me.Caption = Titulo
    '********************************************************************************************************************
    Arq = "C:\Linner\Pedidos_" + TblWorkEmp("Empresa") + "_" + Format(TblWorkEmp("Data"), "MMYYYY") + ".Csv"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, "Registro"; ";";
    Print #1, "Empresa"; ";";
    Print #1, "Usuario"; ";";
    Print #1, "RegFiscal"; ";";
    Print #1, "DataEmissao"; ";";
    Print #1, "Especie"; ";";
    Print #1, "NumeracaoInicial"; ";";
    Print #1, "NumeracaoFinal"; ";";
    Print #1, "Serie"; ";";
    Print #1, "SubSerie"; ";";
    Print #1, "Destinatario"; ";";
    Print #1, "TipoMovimento"; ";";
    Print #1, "Decreto"; ";";
    Print #1, "NaturezaDip"; ";";
    Print #1, "Cfop"; ";";
    Print #1, "Ciopi"; ";";
    Print #1, "Referencia"; ";";
    Print #1, "UF"; ";";
    Print #1, "ValorContabil"; ";";
    Print #1, "BaseCalculoIcms"; ";";
    Print #1, "AliquotaIcms"; ";";
    Print #1, "ImpostoIcms"; ";";
    Print #1, "IsentasIcms"; ";";
    Print #1, "OutrasIcms"; ";";
    Print #1, "IcmsST"; ";";
    Print #1, "VrIcmsSt"; ";";
    Print #1, "Complemento"; ";";
    Print #1, "BaseCalculoIpi"; ";";
    Print #1, "AliquotaIpi"; ";";
    Print #1, "ImpostoIpi"; ";";
    Print #1, "IsentasIpi"; ";";
    Print #1, "OutrasIpi"; ";";
    Print #1, "Observacao"
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaTmp" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        '************************************************************************************************************************
        TblCons.MoveFirst
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, MSqlStr(TblCons("Registro")); ";";                                       'Registro
            Print #1, MSqlStr(TblCons("Empresa")); ";";                                        'Empresa
            Print #1, MSqlStr(TblCons("Usuario")); ";";                                        'Usuario
            Print #1, MSqlStr(TblCons("RegFiscal")); ";";                                      'RegFiscal
            Print #1, Format(TblCons("DataEmissao"), "DD/MM/YYYY"); ";";                       'DataEmissao
            Print #1, MSqlStr(TblCons("Especie")); ";";                                        'Especie
            Print #1, MSqlStr(TblCons("NumeracaoInicial")); ";";                               'NumeracaoInicial
            Print #1, MSqlStr(TblCons("NumeracaoFinal")); ";";                                 'NumeracaoFinal
            Print #1, MSqlStr(TblCons("Serie")); ";";                                          'Serie
            Print #1, MSqlStr(TblCons("SubSerie")); ";";                                       'SubSerie
            Print #1, MSqlStr(TblCons("Destinatario")); ";";                                   'Destinatario
            Print #1, MSqlStr(TblCons("TipoMovimento")); ";";                                  'TipoMovimento
            Print #1, MSqlStr(TblCons("Decreto")); ";";                                        'Decreto
            Print #1, MSqlStr(TblCons("NaturezaDip")); ";";                                    'NaturezaDip
            Print #1, MSqlStr(TblCons("Cfop")); ";";                                           'Cfop
            Print #1, MSqlStr(TblCons("Ciopi")); ";";                                          'Ciopi
            Print #1, MSqlStr(TblCons("Referencia")); ";";                                     'Referencia
            Print #1, MSqlStr(TblCons("UF")); ";";                                             'UF
            Print #1, Trim(PFormat(TblCons("ValorContabil"), "999999999#,##")); ";";           'ValorContabil
            Print #1, Trim(PFormat(TblCons("BaseCalculoIcms"), "999999999#,##")); ";";         'BaseCalculoIcms
            Print #1, Trim(PFormat(TblCons("AliquotaIcms"), "999999999#,##")); ";";            'AliquotaIcms
            Print #1, Trim(PFormat(TblCons("ImpostoIcms"), "999999999#,##")); ";";             'ImpostoIcms
            Print #1, Trim(PFormat(TblCons("IsentasIcms"), "999999999#,##")); ";";             'IsentasIcms
            Print #1, Trim(PFormat(TblCons("OutrasIcms"), "999999999#,##")); ";";              'OutrasIcms
            Print #1, Trim(PFormat(TblCons("IcmsST"), "999999999#,##")); ";";                  'IcmsST
            Print #1, Trim(PFormat(TblCons("VrIcmsSt"), "999999999#,##")); ";";                'VrIcmsSt
            Print #1, Trim(PFormat(TblCons("Complemento"), "999999999#,##")); ";";             'Complemento
            Print #1, Trim(PFormat(TblCons("BaseCalculoIpi"), "999999999#,##")); ";";          'BaseCalculoIpi
            Print #1, Trim(PFormat(TblCons("AliquotaIpi"), "999999999#,##")); ";";             'AliquotaIpi
            Print #1, Trim(PFormat(TblCons("ImpostoIpi"), "999999999#,##")); ";";              'ImpostoIpi
            Print #1, Trim(PFormat(TblCons("IsentasIpi"), "999999999#,##")); ";";              'IsentasIpi
            Print #1, Trim(PFormat(TblCons("OutrasIpi"), "999999999#,##")); ";";               'OutrasIpi
            Print #1, MSqlStr(TblCons("Observacao"))                                           'Observacao
            '********************************************************************************************************************
            TblCons.MoveNext
            '********************************************************************************************************************
        Wend
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblMens = "": DoEvents
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Open "C:\Linner\X.Bat" For Output As #1
    Print #1, MChrStr(Arq)
    Print #1, "EXIT"
    Close #1
    '****************************************************************************************************************************
    RetVal = Shell("C:\Linner\X.Bat", vbHide)
    '****************************************************************************************************************************
End Sub
Private Sub GeraEcf()
    Screen.MousePointer = vbHourglass
    Dim VrIcmsSt                                                               As Double
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Ecfs"
    DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
    SQL = SQL + "("
    SQL = SQL + " ECF          VARCHAR2(3),"
    SQL = SQL + " DATA         DATE,"
    SQL = SQL + " INICIAL      NUMBER(30,4),"
    SQL = SQL + " CONTABIL     NUMBER(30,4),"
    SQL = SQL + " ACUMULADO    NUMBER(30,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivEcfSaldo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
    SQL = SQL + " Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
            SQL = SQL + "(ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
            SQL = SQL + " VALUES("
            SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
            SQL = SQL + MascRetSql + ","
            SQL = SQL + MSqlNum(TblCons("Saldo")) + ","
            SQL = SQL + MSqlNum("0") + ","
            SQL = SQL + MSqlNum("0") + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Ecf,Data,Sum(ValorContabil)AS Contabil,Sum(Cancelado)AS Cancelado " + Chr(13)
    SQL = SQL + " FROM VendaEcf " + Chr(13)
    SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaEcf.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND " + MsqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " AND   Registro IN(SELECT Registro FROM VendaEcfFiscais)"
    SQL = SQL + " GROUP BY Ecf,Data " + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Me.Caption = "Totalizando Ecfs:ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            TotContabil = MVal(TblCons("Contabil")) + MVal(TblCons("Cancelado"))
            SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
            SQL = SQL + " WHERE Data = " + MascRetSql
            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
            Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
            If TblConsSdo.EOF Then
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
                SQL = SQL + "(ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
                SQL = SQL + " VALUES("
                SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
                MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                SQL = SQL + MascRetSql + ","
                SQL = SQL + MSqlNum("0") + ","
                SQL = SQL + MSqlNum(TotContabil) + ","
                SQL = SQL + MSqlNum("0") + ")"
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                SQL = SQL + " Contabil = " + MSqlNum(TotContabil)
                MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                SQL = SQL + " WHERE Data = " + MascRetSql
                SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsSdo = Nothing
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp ORDER BY Ecf,Data"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Me.Caption = "Ajustando Saldos Ecfs:ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = "SELECT  * FROM LivEcfSaldo "
            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
            SQL = SQL + " WHERE Data = " + MascRetSql
            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
            SQL = SQL + " AND Empresa= " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblConsZera = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsZera.EOF) Then
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                SQL = SQL + " Acumulado = Inicial+Contabil "
                MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                SQL = SQL + " WHERE Data = " + MascRetSql
                SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                AbreTabela.SqlSELECT (SQL)
            Else
                If TblCons("Inicial") = 0 Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                    SQL = SQL + " Inicial = " + MSqlNum(SdoEcf) + ","
                    SQL = SQL + " Acumulado = " + MSqlNum(SdoEcf) + "+" + MSqlNum(TblCons("Contabil"))
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                    SQL = SQL + " Acumulado = Inicial+Contabil "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            SQL = "SELECT  Acumulado FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
            SQL = SQL + " WHERE Data = " + MascRetSql
            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
            Set TblConsAcu = AbreTabela.SqlSELECT(SQL)
            SdoEcf = TblConsAcu("Acumulado")
            Set TblConsAcu = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DELETE  " + "T" + UsuarioCodigo + "_LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Arquivo do Livros Fiscal..."
    '****************************************************************************************************************************
    SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmp = TblCons("Cnpj")
    SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    UF = TblConsCep("UF")
    Set TblConsCep = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CadDestinatario WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Destinatario = TblCons("Codigo")
    Else
        Destinatario = "00000-0"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " " + MSqlStr("00000000") + " AS Sequencia," + Chr(13)
    SQL = SQL + " " + MSqlStr("00000000") + " AS Registro," + Chr(13)
    SQL = SQL + " " + MSqlStr("000000") + " AS Inicial," + Chr(13)
    SQL = SQL + " " + MSqlStr("999999") + " AS Final," + Chr(13)
    SQL = SQL + " VendaEcf.Empresa AS Empresa," + Chr(13)
    SQL = SQL + " VendaEcf.Ecf AS Ecf," + Chr(13)
    SQL = SQL + " VendaEcf.Data AS Data," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Aliquota AS Aliquota," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Cfop AS Cfop," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Decreto AS Decreto," + Chr(13)
    SQL = SQL + " SUM(IcmsBase+IcmsIsento+IcmsOutras+IpiCredito)AS Contabil " + "," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IcmsBase)AS IcmsBase," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IcmsST)AS IcmsST," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IcmsIsento)AS IcmsIsento," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IcmsOutras)AS IcmsOutras," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IpiBase)AS IpiBase," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IpiIsento)AS IpiIsento," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IpiOutras)AS IpiOutras," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IpiCredito)AS IpiCredito," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IcmsImposto)AS IcmsImposto," + Chr(13)
    SQL = SQL + " SUM(VendaEcfFiscais.IpiImposto)AS IpiImposto  " + Chr(13)
    SQL = SQL + " FROM VendaEcf," + Chr(13)
    SQL = SQL + "      VendaEcfFiscais   " + Chr(13)
    SQL = SQL + " WHERE VendaEcf.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaEcf.GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaEcf.Registro = VendaEcfFiscais.Registro" + Chr(13)
    SQL = SQL + " AND   VendaEcfFiscais.Registro IN(" + Chr(13)
    SQL = SQL + "                                    SELECT Registro  " + Chr(13)
    SQL = SQL + "                                    FROM VendaEcf " + Chr(13)
    SQL = SQL + "                                    WHERE VendaEcf.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                    AND   Data" + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + " GROUP BY  " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa," + Chr(13)
    SQL = SQL + " VendaEcf.Ecf," + Chr(13)
    SQL = SQL + " VendaEcf.Data," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Aliquota," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Cfop," + Chr(13)
    SQL = SQL + " VendaEcfFiscais.Decreto   " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
    SQL = SQL + " SEQUENCIA = LPAD(ROWNUM,6,'0')"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr(Sequencia)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Sequencia,Empresa,Ecf,Data  " + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
            SQL = SQL + " Registro =(" + Chr(13)
            SQL = SQL + "            SELECT MIN(Registro)" + Chr(13)
            SQL = SQL + "            FROM VendaEcf" + Chr(13)
            SQL = SQL + "            WHERE CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   GerencialOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
            SQL = SQL + "            AND   Data = " + MsqlDat(TblCons("Data")) + Chr(13)
            SQL = SQL + "            AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
            SQL = SQL + " Inicial =(" + Chr(13)
            SQL = SQL + "            SELECT MIN(Inicial)" + Chr(13)
            SQL = SQL + "            FROM VendaEcf" + Chr(13)
            SQL = SQL + "            WHERE CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   GerencialOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
            SQL = SQL + "            AND   Data = " + MsqlDat(TblCons("Data")) + Chr(13)
            SQL = SQL + "            AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Sequencia = " + MSqlStr(TblCons("Sequencia"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
            SQL = SQL + " Final =(" + Chr(13)
            SQL = SQL + "            SELECT MAX(Final)" + Chr(13)
            SQL = SQL + "            FROM VendaEcf" + Chr(13)
            SQL = SQL + "            WHERE CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   GerencialOk IS NULL" + Chr(13)
            SQL = SQL + "            AND   Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
            SQL = SQL + "            AND   Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
            SQL = SQL + "            AND   Data = " + MsqlDat(TblCons("Data")) + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " WHERE Sequencia = " + MSqlStr(TblCons("Sequencia"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
   '****************************************************************************************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
    SQL = SQL + " WHERE VendaEcfFiscaisAgr.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY Data,Ecf,Inicial " + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsVendaEcfFiscais.EOF) Then
        TblConsVendaEcfFiscais.MoveFirst
        '************************************************************************************************************************
        AcDia = ""
        '************************************************************************************************************************
        While Not (TblConsVendaEcfFiscais.EOF)
            '********************************************************************************************************************
            Me.Caption = "Analisando Registro Ecf : " + TblConsVendaEcfFiscais("Registro") + "..."
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                '****************************************************************************************************************
                SQL = " SELECT Cfop,LivrosIcms,LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                Ok = True
                If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                    If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                End If
                If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                '****************************************************************************************************************
                If Ok = True Then
                    '************************************************************************************************************
                    MascTip = "##/##/####": MascCpo = TblConsVendaEcfFiscais("Data"): Mascara: DataSql = MascRetSql
                    '************************************************************************************************************
                    SQL = " SELECT * " + Chr(13)
                    SQL = SQL + " FROM " + Chr(13)
                    SQL = SQL + " VendaEcf" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcfFiscais("Registro")) + Chr(13)
                    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If AcDia <> TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data")) Then
                        SQL = " SELECT Inicial  " + Chr(13)
                        SQL = SQL + " FROM " + Chr(13)
                        SQL = SQL + " LivEcfSaldoTmp " + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Ecf = " + MSqlStr(TblConsVendaEcf("Ecf")) + Chr(13)
                        SQL = SQL + " AND " + Chr(13)
                        MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                        SQL = SQL + " Data = " + MascRetSql
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then Acumulado = TblCons("Inicial")
                        Set TblCons = Nothing
                        AcDia = TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data"))
                    End If
                    '************************************************************************************************************
                    SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivSaidaTmp(" + Chr(13)
                    SQL = SQL + " Registro," + Chr(13)
                    SQL = SQL + " Empresa," + Chr(13)
                    SQL = SQL + " Usuario," + Chr(13)
                    SQL = SQL + " RegFiscal," + Chr(13)
                    SQL = SQL + " DataEmissao," + Chr(13)
                    SQL = SQL + " Especie," + Chr(13)
                    SQL = SQL + " NumeracaoInicial," + Chr(13)
                    SQL = SQL + " NumeracaoFinal," + Chr(13)
                    SQL = SQL + " Serie," + Chr(13)
                    SQL = SQL + " SubSerie," + Chr(13)
                    SQL = SQL + " Destinatario," + Chr(13)
                    SQL = SQL + " TipoMovimento," + Chr(13)
                    SQL = SQL + " Decreto," + Chr(13)
                    SQL = SQL + " NaturezaDip," + Chr(13)
                    SQL = SQL + " Cfop," + Chr(13)
                    SQL = SQL + " Ciopi," + Chr(13)
                    SQL = SQL + " Referencia," + Chr(13)
                    SQL = SQL + " UF," + Chr(13)
                    SQL = SQL + " ValorContabil," + Chr(13)
                    SQL = SQL + " BaseCalculoIcms," + Chr(13)
                    SQL = SQL + " AliquotaIcms," + Chr(13)
                    SQL = SQL + " ImpostoIcms," + Chr(13)
                    SQL = SQL + " IsentasIcms," + Chr(13)
                    SQL = SQL + " OutrasIcms," + Chr(13)
                    SQL = SQL + " IcmsST," + Chr(13)
                    SQL = SQL + " Complemento," + Chr(13)
                    SQL = SQL + " BaseCalculoIpi," + Chr(13)
                    SQL = SQL + " AliquotaIpi," + Chr(13)
                    SQL = SQL + " ImpostoIpi," + Chr(13)
                    SQL = SQL + " IsentasIpi," + Chr(13)
                    SQL = SQL + " OutrasIpi," + Chr(13)
                    SQL = SQL + " Observacao)" + Chr(13)
                    SQL = SQL + " VALUES(" + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + "," + Chr(13)                                                                  'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                        'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + "," + Chr(13)                                                           'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + "," + Chr(13)                                                                 'Regfiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                    SQL = SQL + MascRetSql + "," + Chr(13)                                                                                            'Dataemissao
                    SQL = SQL + MSqlStr("MR") + "," + Chr(13)                                                                                         'Especie
                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Inicial")) + "," + Chr(13)                                                            'Numeracaoinicial
                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Final")) + "," + Chr(13)                                                              'Numeracaofinal
                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + "," + Chr(13)                                                                       'Serie
                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + "," + Chr(13)                                                                       'Subserie
                    SQL = SQL + MSqlStr(Destinatario) + "," + Chr(13)                                                                                 'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + "," + Chr(13)                                                      'Tipomovimento
                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + "," + Chr(13)                                                            'Decreto
                    SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                         'Naturezadip
                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + "," + Chr(13)                                                               'Cfop
                    SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                         'Ciopi
                    Ref = ""
                    SQL = SQL + MSqlStr(Ref) + "," + Chr(13)                                                                                          'Referencia
                    SQL = SQL + MSqlStr(UF) + "," + Chr(13)                                                                                           'Uf
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + "," + Chr(13)                                                           'Valorcontabil
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + "," + Chr(13)                                                           'Basecalculoicms
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + "," + Chr(13)                                                           'Aliquotaicms
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + "," + Chr(13)                                                        'Impostoicms
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + "," + Chr(13)                                                         'Isentasicms
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + "," + Chr(13)                                                         'Outrasicms
                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + "," + Chr(13)                                                             'Icmsst
                    Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Complemento
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Basecalculoipi
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Aliquotaipi
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Impostoipi
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Isentasipi
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                                                          'Outrasipi
                    '************************************************************************************************************
                    Acumulado = Acumulado + TblConsVendaEcfFiscais("Contabil")
                    If Acumulado > 0 Then
                        MascTip = "999.999.99#,##": MascCpo = Acumulado: Mascara                                                                      'Observacao
                        SQL = SQL + MSqlStr("ACUM.DA ECF " + TblConsVendaEcf("Ecf") + " EM " + CStr(Left(Format(TblConsVendaEcf("Data"), "DD/MM"), 5)) + ":" + MascRet + " ") + ")" + Chr(13)
                    Else
                        SQL = SQL + MSqlStr(" ") + ")"
                    End If
                    '************************************************************************************************************
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            TblConsVendaEcfFiscais.MoveNext
        Wend
    End If
    Set TblConsVendaEcfFiscais = Nothing
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Arq = "C:\Linner\Pedidos_" + TblWorkEmp("Empresa") + "_" + Format(TblWorkEmp("Data"), "MMYYYY") + ".Csv"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, "Registro"; ";";
    Print #1, "Empresa"; ";";
    Print #1, "Usuario"; ";";
    Print #1, "RegFiscal"; ";";
    Print #1, "DataEmissao"; ";";
    Print #1, "Especie"; ";";
    Print #1, "NumeracaoInicial"; ";";
    Print #1, "NumeracaoFinal"; ";";
    Print #1, "Serie"; ";";
    Print #1, "SubSerie"; ";";
    Print #1, "Destinatario"; ";";
    Print #1, "TipoMovimento"; ";";
    Print #1, "Decreto"; ";";
    Print #1, "NaturezaDip"; ";";
    Print #1, "Cfop"; ";";
    Print #1, "Ciopi"; ";";
    Print #1, "Referencia"; ";";
    Print #1, "UF"; ";";
    Print #1, "ValorContabil"; ";";
    Print #1, "BaseCalculoIcms"; ";";
    Print #1, "AliquotaIcms"; ";";
    Print #1, "ImpostoIcms"; ";";
    Print #1, "IsentasIcms"; ";";
    Print #1, "OutrasIcms"; ";";
    Print #1, "IcmsST"; ";";
    Print #1, "VrIcmsSt"; ";";
    Print #1, "Complemento"; ";";
    Print #1, "BaseCalculoIpi"; ";";
    Print #1, "AliquotaIpi"; ";";
    Print #1, "ImpostoIpi"; ";";
    Print #1, "IsentasIpi"; ";";
    Print #1, "OutrasIpi"; ";";
    Print #1, "Observacao"
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaTmp" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        '************************************************************************************************************************
        TblCons.MoveFirst
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, MSqlStr(TblCons("Registro")); ";";                                       'Registro
            Print #1, MSqlStr(TblCons("Empresa")); ";";                                        'Empresa
            Print #1, MSqlStr(TblCons("Usuario")); ";";                                        'Usuario
            Print #1, MSqlStr(TblCons("RegFiscal")); ";";                                      'RegFiscal
            Print #1, Format(TblCons("DataEmissao"), "DD/MM/YYYY"); ";";                       'DataEmissao
            Print #1, MSqlStr(TblCons("Especie")); ";";                                        'Especie
            Print #1, MSqlStr(TblCons("NumeracaoInicial")); ";";                               'NumeracaoInicial
            Print #1, MSqlStr(TblCons("NumeracaoFinal")); ";";                                 'NumeracaoFinal
            Print #1, MSqlStr(TblCons("Serie")); ";";                                          'Serie
            Print #1, MSqlStr(TblCons("SubSerie")); ";";                                       'SubSerie
            Print #1, MSqlStr(TblCons("Destinatario")); ";";                                   'Destinatario
            Print #1, MSqlStr(TblCons("TipoMovimento")); ";";                                  'TipoMovimento
            Print #1, MSqlStr(TblCons("Decreto")); ";";                                        'Decreto
            Print #1, MSqlStr(TblCons("NaturezaDip")); ";";                                    'NaturezaDip
            Print #1, MSqlStr(TblCons("Cfop")); ";";                                           'Cfop
            Print #1, MSqlStr(TblCons("Ciopi")); ";";                                          'Ciopi
            Print #1, MSqlStr(TblCons("Referencia")); ";";                                     'Referencia
            Print #1, MSqlStr(TblCons("UF")); ";";                                             'UF
            Print #1, Trim(PFormat(TblCons("ValorContabil"), "999999999#,##")); ";";           'ValorContabil
            Print #1, Trim(PFormat(TblCons("BaseCalculoIcms"), "999999999#,##")); ";";         'BaseCalculoIcms
            Print #1, Trim(PFormat(TblCons("AliquotaIcms"), "999999999#,##")); ";";            'AliquotaIcms
            Print #1, Trim(PFormat(TblCons("ImpostoIcms"), "999999999#,##")); ";";             'ImpostoIcms
            Print #1, Trim(PFormat(TblCons("IsentasIcms"), "999999999#,##")); ";";             'IsentasIcms
            Print #1, Trim(PFormat(TblCons("OutrasIcms"), "999999999#,##")); ";";              'OutrasIcms
            Print #1, Trim(PFormat(TblCons("IcmsST"), "999999999#,##")); ";";                  'IcmsST
            Print #1, Trim(PFormat(TblCons("VrIcmsSt"), "999999999#,##")); ";";                'VrIcmsSt
            Print #1, Trim(PFormat(TblCons("Complemento"), "999999999#,##")); ";";             'Complemento
            Print #1, Trim(PFormat(TblCons("BaseCalculoIpi"), "999999999#,##")); ";";          'BaseCalculoIpi
            Print #1, Trim(PFormat(TblCons("AliquotaIpi"), "999999999#,##")); ";";             'AliquotaIpi
            Print #1, Trim(PFormat(TblCons("ImpostoIpi"), "999999999#,##")); ";";              'ImpostoIpi
            Print #1, Trim(PFormat(TblCons("IsentasIpi"), "999999999#,##")); ";";              'IsentasIpi
            Print #1, Trim(PFormat(TblCons("OutrasIpi"), "999999999#,##")); ";";               'OutrasIpi
            Print #1, MSqlStr(TblCons("Observacao"))                                           'Observacao
            '********************************************************************************************************************
            TblCons.MoveNext
            '********************************************************************************************************************
        Wend
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblMens = "": DoEvents
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Open "C:\Linner\X.Bat" For Output As #1
    Print #1, MChrStr(Arq)
    Print #1, "EXIT"
    Close #1
    '****************************************************************************************************************************
    RetVal = Shell("C:\Linner\X.Bat", vbHide)
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


