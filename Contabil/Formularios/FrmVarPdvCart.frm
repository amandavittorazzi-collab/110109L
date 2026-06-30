VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarPdvCart 
   Caption         =   "Importação PDV para o  Carteira"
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
   Icon            =   "FrmVarPdvCart.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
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
         Picture         =   "FrmVarPdvCart.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5300
         Width           =   4500
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   800
         Left            =   700
         Picture         =   "FrmVarPdvCart.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   5300
         Width           =   4500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1485
         Left            =   300
         TabIndex        =   1
         Top             =   250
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
            Caption         =   "Este programa gera os arquivos do PDV para o Sistema Carteira"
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
         Top             =   4410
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
         Picture         =   "FrmVarPdvCart.frx":0E1E
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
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
         TabIndex        =   11
         Top             =   4500
         Visible         =   0   'False
         Width           =   3075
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
         TabIndex        =   10
         Top             =   4800
         Visible         =   0   'False
         Width           =   6400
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
         Picture         =   "FrmVarPdvCart.frx":0E3A
         Stretch         =   -1  'True
         Top             =   1100
         Width           =   3030
      End
   End
End
Attribute VB_Name = "FrmVarPdvCart"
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
    If Index = 0 Then TxtArqCam = "4": LblArqProd = "&Finalizadora:": TxtArqCam.Width = 1500: TxtArqCam.ToolTipText = "Separar por vírgula para mais de um finalizador": Exit Sub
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
     Open "C:\Linner\Convenio.Log" For Output As #2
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
         If Mid(Wz, 16, 2) = "03" And (Mid$(Wz, 118, 3) = "005" Or Mid$(Wz, 118, 3) = "007") Then
             Empresa = MFormat(Loja, "{##}")
             Especie = "CV"
             Documento = MFormat(Mid(Wz, 1, 6), "{######}")
             Documento = Documento + "-" + MFormat(Mid(Wz, 99, 2), "{##}")
             Emissao = Mid(Wz, 111, 2) + "/" + Mid(Wz, 109, 2) + "/" + Mid(Wz, 105, 4)
             If CDate(TblWorkEmp("Data")) = CDate(Emissao) Then
                        DestinatarioCnpjCpf = MFormat(Mid(Wz, 121, 19), "{###################}")
                        DestinatarioCnpj = MFormat(Mid(DestinatarioCnpjCpf, 6, 14), "{##.###.###/####-##}")
                        DestinatarioCpf = MFormat(Mid(DestinatarioCnpjCpf, 9, 11), "{###.###.###-##}")
                        SQL = "SELECT Codigo FROM CadDestinatario " + Chr(13)
                        SQL = SQL + " WHERE CnpjCpf  = " + MSqlStr(DestinatarioCnpj)
                        SQL = SQL + " OR    CnpjCpf  = " + MSqlStr(DestinatarioCpf)
                        Set TblConsCadDestinatario = AbreTabela.SqlSELECT(SQL)
                        If TblConsCadDestinatario.EOF Then
                           Destinatario = Left(Destinatario + Space(7), 7)
                        Else
                           Destinatario = TblConsCadDestinatario("Codigo")
                        End If
                        Set TblConsCadDestinatario = Nothing
                        '********************************************************************************************************************
                        DestinatarioCod = Left(Destinatario + Space(7), 7)
                        DestinatarioCod = MCalcDac(Mid(Wz, 89, 5))
                        '********************************************************************************************************************
                        Valor = MVal(Mid(Wz, 59, 12)) / 100
                        '********************************************************************************************************************
                        Print #2, " Linha:" + MFormat(Linha, "######"); " ";
                        Print #2, " Destinatario:"; Destinatario; " ";
                        Print #2, " Numero:"; Documento; " ";
                        Print #2, " Esp:CV ";
                        Print #2, " Doc:"; Documento; " ";
                        Print #2, " Emissao:"; Emissao; " ";
                        Print #2, " Valor:"; Valor; " ";
                        '********************************************************************************************************************
                        '************************************* TESTA EXISTENCIA *************************************************************
                        '********************************************************************************************************************
                        SQL = "SELECT Registro,Vencimento FROM CartDocumento " + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
                        SQL = SQL + " AND   Especie = " + MSqlStr(Especie) + Chr(13)
                        SQL = SQL + " AND   Documento = " + MSqlStr(Documento)
                        Set TblCartDocumentoAux = AbreTabela.SqlSELECT(SQL)
                        If TblCartDocumentoAux.EOF Then
                            SQL = "SELECT Condicao1,Local FROM CadDestinatario " + Chr(13)
                            SQL = SQL + " WHERE Codigo = " + MSqlStr(Destinatario)
                            Set TblCartDocumentoCli = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCartDocumentoCli.EOF) Then
                                Status = TblCartDocumentoCli("Condicao1")
                                CodLocal = TblCartDocumentoCli("Local")
                                Vencimento = CalcularStatus(Status, CDate(Emissao))
                            Else
                               Print #2, " DESTINATÁRIO " + DestinatarioCod + "NÃO CADASTRADO  "; Tab(150); "<<<<--REJEITADO "
                               Set TblCartDocumentoCli = Nothing
                               GoTo 1000
                            End If
                            Set TblCartDocumentoCli = Nothing
                            '****************************************************************************************************************
                            '********************************* TIPO RECEBIMENTO *************************************************************
                            '****************************************************************************************************************
                            SQL = "SELECT TipoRecebimento FROM CadLocCobranca " + Chr(13)
                            SQL = SQL + " WHERE Codigo = " + MSqlStr(CodLocal)
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCons.EOF) Then
                                TipoEntrada = "127"
                                TipoRecebimento = MFormat(TblCons("TipoRecebimento"), "{###}")
                            End If
                            Set TblCons = Nothing
                            '****************************************************************************************************************
                            UltRegistro = PSqlRegSeq("CartDocumento")
                            '****************************************************************************************************************
                            SQL = "INSERT INTO CartDocumento (" + Chr(13)
                            SQL = SQL + "Registro ," + Chr(13)
                            SQL = SQL + "Empresa ," + Chr(13)
                            SQL = SQL + "Especie ," + Chr(13)
                            SQL = SQL + "Documento ," + Chr(13)
                            SQL = SQL + "Parcial ," + Chr(13)
                            SQL = SQL + "Devedor ," + Chr(13)
                            SQL = SQL + "Emissao ," + Chr(13)
                            SQL = SQL + "Vencimento ," + Chr(13)
                            SQL = SQL + "Pagamento ," + Chr(13)
                            SQL = SQL + "Valor ," + Chr(13)
                            SQL = SQL + "ValorPago ," + Chr(13)
                            SQL = SQL + "ValorJuros ," + Chr(13)
                            SQL = SQL + "ValorDescontos ," + Chr(13)
                            SQL = SQL + "Local ," + Chr(13)
                            SQL = SQL + "TipoEntrada ," + Chr(13)
                            SQL = SQL + "TipoRecebimento ," + Chr(13)
                            SQL = SQL + "Associado ," + Chr(13)
                            SQL = SQL + "Observacao )" + Chr(13)
                            SQL = SQL + "VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(UltRegistro) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Empresa) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Especie) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Documento) + " ," + Chr(13)
                            SQL = SQL + AspTip + "00" + AspTip + "," + Chr(13)                ' Parcial
                            SQL = SQL + MSqlStr(Destinatario) + " ," + Chr(13)
                            SQL = SQL + MSqlDat(Emissao) + " ," + Chr(13)
                            SQL = SQL + MSqlDat(Vencimento) + " ," + Chr(13)
                            SQL = SQL + "NULL " + ", " + Chr(13)
                            SQL = SQL + MSqlNum(Valor) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(CodLocal) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(TipoEntrada) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(TipoRecebimento) + " ," + Chr(13)
                            SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
                            SQL = SQL + AspTip + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni) + AspTip + ")"     'OBSERVACAO
                            AbreTabela.SqlSELECT (SQL)
                            Print #2, " Vencimento:"; Vencimento; " ";
                            Print #2, " Reg:"; UltRegistro; Tab(150); "<<<<--INCLUIDO  "
                        Else
                            Print #2, " Vencimento:"; TblCartDocumentoAux("Vencimento"); " ";
                            Print #2, " Reg:"; TblCartDocumentoAux("Registro"); Tab(150); "<<<<--JA EXISTIA "
                        End If
             End If
1000
         End If
         Set TblCartDocumentoAux = Nothing
        '****************************************************************************************************************
        LblNome = "D:" + Documento + "   R:" + UltRegistro + "   L:" + Trim(MFormat(Linha, "######"))
        DoEvents
        '****************************************************************************************************************
     Wend
     '****************************************************************************************************************************
     Termometro.Value = Termometro.Max
     '****************************************************************************************************************************
     Me.Caption = "Ajustando Valores ..."
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorJuros = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorJuros IS NULL "
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorDescontos = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorDescontos IS NULL "
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago IS NULL"
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago = " + MSqlStr("0")
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Close
     '****************************************************************************************************************************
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
     Arq = "C:\Linner\Convenio.Log"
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
     Open "C:\Linner\Convenio.Log" For Output As #2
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
         If InStr(Mid(Wz, 25, 1), Trim(TxtArqCam)) <> 0 Then
             Empresa = MFormat(Loja, "{##}")
             Especie = "CV"
             Documento = MFormat(Mid(Wz, 14, 6), "{######}")
             Documento = Documento + "-" + MFormat(Mid(Wz, 10, 2), "{##}")
             Emissao = Mid(Wz, 7, 2) + "/" + Mid(Wz, 5, 2) + "/" + Mid(Wz, 1, 4)
             If CDate(TblWorkEmp("Data")) = CDate(Emissao) Then
                        DestinatarioCod = MFormat(MVal(Mid(Wz, 121, 16)), "#####-#")
                        '********************************************************************************************************************
                        Valor = MVal(Mid(Wz, 27, 12)) / 100
                        '********************************************************************************************************************
                        Print #2, " Linha:" + MFormat(Linha, "######"); " ";
                        Print #2, " Destinatario:"; DestinatarioCod; " ";
                        Print #2, " Numero:"; Documento; " ";
                        Print #2, " Esp:CV ";
                        Print #2, " Doc:"; Documento; " ";
                        Print #2, " Emissao:"; Emissao; " ";
                        Print #2, " Valor:"; PFormat(Valor, "999.999.99#,##"); " ";
                        '********************************************************************************************************************
                        '************************************* TESTA EXISTENCIA *************************************************************
                        '********************************************************************************************************************
                        SQL = "SELECT Registro,Vencimento FROM CartDocumento " + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
                        SQL = SQL + " AND   Especie = " + MSqlStr(Especie) + Chr(13)
                        SQL = SQL + " AND   Documento = " + MSqlStr(Documento)
                        Set TblCartDocumentoAux = AbreTabela.SqlSELECT(SQL)
                        If TblCartDocumentoAux.EOF Then
                            SQL = "SELECT Condicao1,Local FROM CadDestinatario " + Chr(13)
                            SQL = SQL + " WHERE Codigo = " + MSqlStr(DestinatarioCod)
                            Set TblCartDocumentoCli = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCartDocumentoCli.EOF) Then
                                Status = TblCartDocumentoCli("Condicao1")
                                CodLocal = TblCartDocumentoCli("Local")
                                Vencimento = CalcularStatus(Status, CDate(Emissao))
                            Else
                               Print #2, " DESTINATÁRIO " + DestinatarioCod + "NÃO CADASTRADO  "; Tab(160); "<<<<--REJEITADO "
                               Set TblCartDocumentoCli = Nothing
                               GoTo 1000
                            End If
                            Set TblCartDocumentoCli = Nothing
                            '****************************************************************************************************************
                            '********************************* TIPO RECEBIMENTO *************************************************************
                            '****************************************************************************************************************
                            SQL = "SELECT TipoRecebimento FROM CadLocCobranca " + Chr(13)
                            SQL = SQL + " WHERE Codigo = " + MSqlStr(CodLocal)
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCons.EOF) Then
                                TipoEntrada = "127"
                                TipoRecebimento = MFormat(TblCons("TipoRecebimento"), "{###}")
                            End If
                            Set TblCons = Nothing
                            '****************************************************************************************************************
                            UltRegistro = PSqlRegSeq("CartDocumento")
                            '****************************************************************************************************************
                            SQL = "INSERT INTO CartDocumento (" + Chr(13)
                            SQL = SQL + "Registro ," + Chr(13)
                            SQL = SQL + "Empresa ," + Chr(13)
                            SQL = SQL + "Especie ," + Chr(13)
                            SQL = SQL + "Documento ," + Chr(13)
                            SQL = SQL + "Parcial ," + Chr(13)
                            SQL = SQL + "Devedor ," + Chr(13)
                            SQL = SQL + "Emissao ," + Chr(13)
                            SQL = SQL + "Vencimento ," + Chr(13)
                            SQL = SQL + "Pagamento ," + Chr(13)
                            SQL = SQL + "Valor ," + Chr(13)
                            SQL = SQL + "ValorPago ," + Chr(13)
                            SQL = SQL + "ValorJuros ," + Chr(13)
                            SQL = SQL + "ValorDescontos ," + Chr(13)
                            SQL = SQL + "Local ," + Chr(13)
                            SQL = SQL + "TipoEntrada ," + Chr(13)
                            SQL = SQL + "TipoRecebimento ," + Chr(13)
                            SQL = SQL + "Associado ," + Chr(13)
                            SQL = SQL + "Observacao )" + Chr(13)
                            SQL = SQL + "VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(UltRegistro) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Empresa) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Especie) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(Documento) + " ," + Chr(13)
                            SQL = SQL + AspTip + "00" + AspTip + "," + Chr(13)                                    'PARCIAL
                            SQL = SQL + MSqlStr(DestinatarioCod) + " ," + Chr(13)
                            SQL = SQL + MSqlDat(Emissao) + " ," + Chr(13)
                            SQL = SQL + MSqlDat(Vencimento) + " ," + Chr(13)
                            SQL = SQL + "NULL " + ", " + Chr(13)
                            SQL = SQL + MSqlNum(Valor) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(CodLocal) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(TipoEntrada) + " ," + Chr(13)
                            SQL = SQL + MSqlStr(TipoRecebimento) + " ," + Chr(13)
                            SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
                            SQL = SQL + AspTip + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni) + AspTip + ")"     'OBSERVACAO
                            AbreTabela.SqlSELECT (SQL)
                            Print #2, " Vencimento:"; Vencimento; " ";
                            Print #2, " Reg:"; UltRegistro; Tab(160); "<<<<--INCLUIDO  "
                        Else
                            Print #2, " Vencimento:"; TblCartDocumentoAux("Vencimento"); " ";
                            Print #2, " Reg:"; TblCartDocumentoAux("Registro"); Tab(160); "<<<<--JA EXISTIA "
                        End If
             End If
1000
         End If
         Set TblCartDocumentoAux = Nothing
        '****************************************************************************************************************
        LblNome = "D:" + Documento + "   R:" + UltRegistro + "   L:" + Trim(MFormat(Linha, "######"))
        DoEvents
        '****************************************************************************************************************
     Wend
     '****************************************************************************************************************************
     Termometro.Value = Termometro.Max
     '****************************************************************************************************************************
     Me.Caption = "Ajustando Valores ..."
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorJuros = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorJuros IS NULL "
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorDescontos = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorDescontos IS NULL "
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago IS NULL"
     AbreTabela.SqlSELECT (SQL)
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago = " + MSqlStr("0")
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Close
     '****************************************************************************************************************************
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
     Arq = "C:\Linner\Convenio.Log"
     RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
     '****************************************************************************************************************************
     Unload Me
End Sub
Private Sub ImportarEConect()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Open "C:\Linner\Convenio.Log" For Output As #2
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    SQL = " SELECT * FROM TB_BDC_MOVI_FINALIZADORA" + Chr(13)
    SQL = SQL + " WHERE CODIGO_FINALIZADORA IN (5)" + Chr(13)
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
            LblLinha.Caption = PFormat(TblConsMov("NUMERO_CUPOM"), "{#######}")
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Empresa = TblWorkEmp("Empresa")
            Especie = "CV"
            Documento = PFormat(TblConsMov("NUMERO_CUPOM"), "{######}") + "-" + PFormat(TblConsMov("NUMERO_PDV"), "{##}")
            Emissao = DataBase
            '********************************************************************************************************************
            Destinatario = PFormat(TblConsMov("CODIGO_CONVENIADO"), "{#####-#}")
            '********************************************************************************************************************
            Valor = PFormat(TblConsMov("VALOR"), "9999999#.##")
            '********************************************************************************************************************
            Print #2, " Cupom:" + LblLinha.Caption; " ";
            Print #2, " Destinatario:"; Destinatario; " ";
            Print #2, " Numero:"; Documento; " ";
            Print #2, " Esp:CV ";
            Print #2, " Doc:"; Documento; " ";
            Print #2, " Emissao:"; Emissao; " ";
            Print #2, " Valor:"; Valor; " ";
            '********************************************************************************************************************
            '************************************* TESTA EXISTENCIA *************************************************************
            '********************************************************************************************************************
            SQL = "SELECT Registro,Vencimento FROM CartDocumento " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
            SQL = SQL + " AND   Especie = " + MSqlStr(Especie) + Chr(13)
            SQL = SQL + " AND   Documento = " + MSqlStr(Documento)
            Set TblCartDocumentoAux = AbreTabela.SqlSELECT(SQL)
            If TblCartDocumentoAux.EOF Then
                SQL = "SELECT Condicao1,Local FROM CadDestinatario " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(Destinatario)
                Set TblCartDocumentoCli = AbreTabela.SqlSELECT(SQL)
                If Not (TblCartDocumentoCli.EOF) Then
                    Status = TblCartDocumentoCli("Condicao1")
                    CodLocal = TblCartDocumentoCli("Local")
                    Vencimento = CalcularStatus(Status, CDate(Emissao))
                Else
                   Print #2, " DESTINATÁRIO " + DestinatarioCod + "NÃO CADASTRADO  "; Tab(150); "<<<<--REJEITADO "
                   Set TblCartDocumentoCli = Nothing
                   GoTo 1000
                End If
                Set TblCartDocumentoCli = Nothing
                '****************************************************************************************************************
                '********************************* TIPO RECEBIMENTO *************************************************************
                '****************************************************************************************************************
                SQL = "SELECT TipoRecebimento FROM CadLocCobranca " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodLocal)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TipoEntrada = "127"
                    TipoRecebimento = MFormat(TblCons("TipoRecebimento"), "{###}")
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                UltRegistro = PSqlRegSeq("CartDocumento")
                '****************************************************************************************************************
                SQL = "INSERT INTO CartDocumento (" + Chr(13)
                SQL = SQL + "Registro ," + Chr(13)
                SQL = SQL + "Empresa ," + Chr(13)
                SQL = SQL + "Especie ," + Chr(13)
                SQL = SQL + "Documento ," + Chr(13)
                SQL = SQL + "Parcial ," + Chr(13)
                SQL = SQL + "Devedor ," + Chr(13)
                SQL = SQL + "Emissao ," + Chr(13)
                SQL = SQL + "Vencimento ," + Chr(13)
                SQL = SQL + "Pagamento ," + Chr(13)
                SQL = SQL + "Valor ," + Chr(13)
                SQL = SQL + "ValorPago ," + Chr(13)
                SQL = SQL + "ValorJuros ," + Chr(13)
                SQL = SQL + "ValorDescontos ," + Chr(13)
                SQL = SQL + "Local ," + Chr(13)
                SQL = SQL + "TipoEntrada ," + Chr(13)
                SQL = SQL + "TipoRecebimento ," + Chr(13)
                SQL = SQL + "Associado ," + Chr(13)
                SQL = SQL + "Observacao )" + Chr(13)
                SQL = SQL + "VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(UltRegistro) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Empresa) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Especie) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Documento) + " ," + Chr(13)
                SQL = SQL + AspTip + "00" + AspTip + "," + Chr(13)                                    ' PARCIAL
                SQL = SQL + MSqlStr(Destinatario) + " ," + Chr(13)
                SQL = SQL + MSqlDat(Emissao) + " ," + Chr(13)
                SQL = SQL + MSqlDat(Vencimento) + " ," + Chr(13)
                SQL = SQL + "NULL " + ", " + Chr(13)
                SQL = SQL + MSqlNum(Valor) + " ," + Chr(13)
                SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                SQL = SQL + MSqlNum(0) + " ," + Chr(13)
                SQL = SQL + MSqlStr(CodLocal) + " ," + Chr(13)
                SQL = SQL + MSqlStr(TipoEntrada) + " ," + Chr(13)
                SQL = SQL + MSqlStr(TipoRecebimento) + " ," + Chr(13)
                SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
                SQL = SQL + AspTip + "CARGA BASE E-CONECT" + AspTip + ")"                             'OBSERVACAO
                AbreTabela.SqlSELECT (SQL)
                Print #2, " Vencimento:"; Vencimento; " ";
                Print #2, " Reg:"; UltRegistro; Tab(160); "<<<<--INCLUIDO  "
            Else
                Print #2, " Vencimento:"; TblCartDocumentoAux("Vencimento"); " ";
                Print #2, " Reg:"; TblCartDocumentoAux("Registro"); Tab(160); "<<<<--JA EXISTIA "
            End If
            Set TblCartDocumentoAux = Nothing
1000
            TblConsMov.MoveNext
            '****************************************************************************************************************
            LblNome = "D:" + Documento + "   R:" + UltRegistro + "   C:" + LblLinha.Caption
            DoEvents
           '****************************************************************************************************************
        Wend
     End If
     '****************************************************************************************************************************
     Termometro.Value = Termometro.Max
     '****************************************************************************************************************************
     Me.Caption = "Ajustando Valores ..."
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorJuros = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorJuros IS NULL "
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorDescontos = " + MSqlStr("0") + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "ValorDescontos IS NULL "
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago IS NULL"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = "UPDATE CartDocumento SET" + Chr(13)
     SQL = SQL + "ValorPago = Valor" + Chr(13)
     SQL = SQL + " WHERE " + Chr(13)
     SQL = SQL + "Pagamento IS NOT NULL "
     SQL = SQL + " AND " + Chr(13)
     SQL = SQL + "ValorPago = " + MSqlStr("0")
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Close
     '****************************************************************************************************************************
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
     Arq = "C:\Linner\Convenio.Log"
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
