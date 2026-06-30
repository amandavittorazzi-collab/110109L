VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmCartDocumentoRx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação de Documentos"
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
   Icon            =   "FrmCartDocumentoRx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5790
      Top             =   5700
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   1020
         Left            =   210
         Picture         =   "FrmCartDocumentoRx.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5250
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1020
         Left            =   6210
         Picture         =   "FrmCartDocumentoRx.frx":12B4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5250
         Width           =   5000
      End
      Begin VBUProgressBarControl.VBUProgress Termometro1 
         Height          =   200
         Left            =   210
         Top             =   4700
         Visible         =   0   'False
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   344
         ForeColor       =   -2147483646
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   65535
         Picture         =   "FrmCartDocumentoRx.frx":15BE
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4365
         Left            =   210
         TabIndex        =   1
         Top             =   240
         Width           =   11025
         _Version        =   65536
         _ExtentX        =   19447
         _ExtentY        =   7699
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
         Begin VB.Frame Frame1 
            Height          =   3825
            Left            =   180
            TabIndex        =   2
            Top             =   300
            Width           =   5385
            Begin VB.CheckBox ChkRecebimento 
               Caption         =   "Importar Também Recebimentos"
               ForeColor       =   &H000000C0&
               Height          =   375
               Left            =   1320
               TabIndex        =   12
               Top             =   1860
               Value           =   1  'Checked
               Width           =   2745
            End
            Begin VB.TextBox TxtCam 
               Height          =   315
               Left            =   100
               MaxLength       =   10
               TabIndex        =   8
               Top             =   3420
               Width           =   5055
            End
            Begin VB.TextBox TxtLoja 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1170
               MaxLength       =   10
               TabIndex        =   5
               Top             =   2600
               Width           =   405
            End
            Begin VB.TextBox TxtDataBase 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3780
               MaxLength       =   10
               TabIndex        =   4
               Top             =   2600
               Width           =   1335
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Caminho do Out  :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   105
               TabIndex        =   9
               Top             =   3150
               Width           =   1725
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Empresa :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   105
               TabIndex        =   7
               Top             =   2595
               Width           =   945
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Data  :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   2970
               TabIndex        =   6
               Top             =   2595
               Width           =   615
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   "Importação de Documentos   48 CONVENIO - OUT"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   20.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   1890
               Left            =   240
               TabIndex        =   3
               Top             =   210
               Width           =   4740
            End
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3825
            Left            =   6500
            Picture         =   "FrmCartDocumentoRx.frx":15DA
            Stretch         =   -1  'True
            Top             =   400
            Width           =   4245
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro2 
         Height          =   200
         Left            =   210
         Top             =   5000
         Visible         =   0   'False
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   344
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
         Picture         =   "FrmCartDocumentoRx.frx":F1B7
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmCartDocumentoRx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (Screen.Width - Width) / 2 - 100, (Screen.Height - Height) / 2 - 950 - 180
    '****************************************************************************************************************************
    Termometro1.Visible = False
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Me.Show
    MascTip = "##/##/####": MascCpo$ = CStr(Format(Date, "DD/MM/YYYY")): Mascara: TxtDataBase = MascRet
    On Error Resume Next: Transfer = "APENAS CALCULO": FrmVendaStatus.Show: On Error GoTo 0
    TxtLoja = TblWorkEmp("Empresa")
    TxtLoja.SetFocus
    TxtCam = "F:\VAREJO\"
End Sub
Private Sub CmdImpOK_Click()
    CmdImpOK.Enabled = False
    Importar
End Sub
Private Sub Importar()
    Dim Regs As String
    Dim Registro As Double
    Dim Cartao As String
    Dim Loja As String
    Dim Checkout As String
    Dim DataImp As String
    Dim ContLinha As Integer
    Dim SQLDoc As String
    '****************************************************************************************************************************
    '********************************************* LOJA *************************************************************************
    '****************************************************************************************************************************
    Loja = TxtLoja
    DataImp = Format(TxtDataBase, "DDMMYY")
    MascTip = "##": MascCpo = Loja: Mascara: Loja = MascRet
    '****************************************************************************************************************************
    Ok = 0
    For Chk = 1 To 99
        Arq = TxtCam + "OUT" + MFormat(Chk, "##") + ".TXT"
        If ArquivExiste(Arq) Then Ok = Ok + 1
    Next Chk
    If Ok = 0 Then
        MsgBox "Não existe OUTs a serem efetivadas em " + TxtCam, vbCritical, "Atenção!"
        TxtLoja.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro1.Value = 0
    Termometro1.Max = Ok + 1
    Termometro1.Min = 0
    Termometro1.Visible = True
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    QtdDoc = 0
    '****************************************************************************************************************************
    Open "C:\LINNER\CartDocumentoRx.Log" For Output As #2
    '****************************************************************************************************************************
    Termometro2.Visible = True
    For Chk = 1 To 99
        NumOut = MFormat(Chk, "##")
        Arq = TxtCam + "OUT" + NumOut + ".TXT"
        If ArquivExiste(Arq) Then
            Termometro1.Value = Termometro1.Value + 1
            '********************************************************************************************************************
            Termometro2.Value = 0
            Termometro2.Max = FileLen(Arq)
            Termometro2.Min = 0
            Termometro2.Value = 0
            NLinIni = 0
            OkData = False
            '********************************************************************************************************************
            Open Arq For Input Access Read Shared As #1
            '********************************************************************************************************************
            While Not (EOF(1))
                Line Input #1, Wz
                NLinIni = NLinIni + 1
                Termometro2.Value = Termometro2.Value + Len(Wz)
                If Left$(Wz, 2) = "F " And Replace(Mid(Wz, 3, 10), "-", "/") = Format(TxtDataBase, "MM/DD/YYYY") Then OkData = True
                If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") = Format(TxtDataBase, "MM/DD/YYYY") Then OkData = True
                If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") <> Format(TxtDataBase, "MM/DD/YYYY") Then OkData = False
                If Left(Wz, 7) = "1 CUPOM" Then Cupom = Mid(Wz, 11, 6)
                If OkData = True And Left$(Wz, 5) = "48CON" Then
                    '************************************************************************************************************
                    CvCnpjCpf = Mid(Wz, 27, 14)
                    MascTip = "##############": MascCpo = CvCnpjCpf: Mascara: CvCnpjCpf = MascRet
                    CvNumero = Cupom
                    MascTip = "######": MascCpo = CvNumero: Mascara: CvNumero = MascRet
                    CvValor = Val(Mid(Wz, 15, 12))
                    CvPlaca = Mid(Wz, 76, 7)
                    '************************************************************************************************************
                    CpoEmpresa = TxtLoja
                    CpoEspecie = "CV"
                    CpoDocumento = CvNumero
                    CpoTipoEntrada = "127"
                    CpoTipoRecebimento = "127"
                    CpoLocal = "01"
                    '************************************************************************************************************
                    Cnpj = Mid(CvCnpjCpf, 1, 2) + "." + Mid(CvCnpjCpf, 3, 3) + "." + Mid(CvCnpjCpf, 6, 3) + "/" + Mid(CvCnpjCpf, 9, 4) + "-" + Mid(CvCnpjCpf, 13, 2)
                    Cpf = Mid(CvCnpjCpf, 4, 3) + "." + Mid(CvCnpjCpf, 7, 3) + "." + Mid(CvCnpjCpf, 10, 3) + "-" + Mid(CvCnpjCpf, 13, 2)
                    '************************************************************************************************************
                    SQL = "SELECT * FROM CadDestinatario "
                    SQL = SQL + " WHERE "
                    SQL = SQL + " CnpjCpf = " + AspTip + Cnpj + AspTip
                    Set TblCli = AbreTabela.SqlSELECT(SQL)
                    If TblCli.EOF Then
                        Set TblCli = Nothing
                        SQL = "SELECT * FROM CadDestinatario "
                        SQL = SQL + " WHERE "
                        SQL = SQL + " CnpjCpf = " + AspTip + Cpf + AspTip
                        Set TblCli = AbreTabela.SqlSELECT(SQL)
                        If TblCli.EOF Then
                            Set TblCli = Nothing
                            MascTip = "99999999#,##": MascCpo = CvValor: Mascara
                            MsgBox "DEVEDOR NÃO CADASTRADO : " + Chr(13) + Chr(13) + "CNPJ/CPF:" + CvCnpjCpf + Chr(13) + Chr(13) + "DOC:" + CpoDocumento + "  VR:" + MascRet, vbCritical, Arq + " - Linha:" + CStr(NLinIni)
                            MsgBox "IMPORTAÇÃO ABORTADA ....", vbCritical, "Atenção!!! "
                            '********************************************************************************************************
                            Print #2, "IMPORTAÇÃO ABORTADA ....  DEVEDOR NÃO CADASTRADO : " + Chr(13) + Chr(13) + "CNPJ/CPF:" + CvCnpjCpf + Chr(13) + Chr(13) + "DOC:" + CpoDocumento + "  VR:" + MascRet + Arq + " - LINHA:" + CStr(NLinIni)
                            '********************************************************************************************************
                            Screen.MousePointer = 0
                            Arquivo.RollbackTrans
                            '********************************************************************************************************
                            Set TblCons = Nothing
                            Close
                            '********************************************************************************************************
                            RetVal = Shell("NotePad " + Arq, vbMaximizedFocus)
                            RetVal = Shell("NotePad C:\LINNER\CartDocumentoRx.Log", vbMaximizedFocus)
                            '********************************************************************************************************
                            Me.Caption = Titulo: DoEvents
                            '********************************************************************************************************
                            TxtLoja.SetFocus
                            '********************************************************************************************************
                            Exit Sub
                        End If
                    End If
                    '************************************************************************************************************
                    SQL = "SELECT Registro FROM CartDocumento " + Chr(13)
                    SQL = SQL + " WHERE Devedor = " + MSqlStr(TblCli("Codigo")) + Chr(13)
                    SQL = SQL + " AND   Especie = " + MSqlStr("CV") + Chr(13)
                    SQL = SQL + " AND   Documento = " + MSqlStr(CvNumero + "-" + NumOut) + Chr(13)
                    SQL = SQL + " AND   Emissao = " + MSqlDat(TxtDataBase)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        If IsNull(TblCli("Condicao1")) Then
                            Screen.MousePointer = 0
                            MsgBox "            CLIENTE : " + TblCli("Codigo") + Chr(13) + Chr(13) + "    SEM CONDIÇÃO DE PAGAMENTO" + Chr(13) + Chr(13) + "PROCESSO ABORTADO - VERIFIQUE!!!!", vbCritical, "ATENÇÃO !!!"
                            '********************************************************************************************************
                            Print #2, "IMPORTAÇÃO ABORTADA ....  CLIENTE : " + TblCli("Codigo") + Chr(13) + Chr(13) + "    SEM CONDIÇÃO DE PAGAMENTO    " + Arq + " - LINHA:" + CStr(NLinIni)
                            '********************************************************************************************************
                            Print #2, "IMPORTAÇÃO ABORTADA ....  DEVEDOR NÃO CADASTRADO : " + Chr(13) + Chr(13) + "CNPJ/CPF:" + CvCnpjCpf + Chr(13) + Chr(13) + "DOC:" + CpoDocumento + "  VR:" + MascRet + Arq + " - LINHA:" + CStr(NLinIni)
                            '********************************************************************************************************
                            Screen.MousePointer = 0
                            Arquivo.RollbackTrans
                            '********************************************************************************************************
                            Set TblCons = Nothing
                            Close
                            '********************************************************************************************************
                            RetVal = Shell("NotePad " + Arq, vbMaximizedFocus)
                            RetVal = Shell("NotePad C:\LINNER\CartDocumentoRx.Log", vbMaximizedFocus)
                            '********************************************************************************************************
                            Me.Caption = Titulo: DoEvents
                            '********************************************************************************************************
                            TxtLoja.SetFocus
                            '********************************************************************************************************
                            Exit Sub
                        End If
                        Vencimento = CalcularStatus(TblCli("Condicao1"), TxtDataBase)
                        Set TblConsStatus = Nothing
                        '********************************************************************************************************
                        QtdDoc = QtdDoc + 1
                        SQL = "INSERT INTO CartDocumento (" + Chr(13)
                        SQL = SQL + "Registro," + Chr(13)
                        SQL = SQL + "Empresa," + Chr(13)
                        SQL = SQL + "Especie," + Chr(13)
                        SQL = SQL + "Documento," + Chr(13)
                        SQL = SQL + "Parcial," + Chr(13)
                        SQL = SQL + "Devedor," + Chr(13)
                        SQL = SQL + "Emissao," + Chr(13)
                        SQL = SQL + "Vencimento," + Chr(13)
                        SQL = SQL + "Pagamento," + Chr(13)
                        SQL = SQL + "Associado," + Chr(13)
                        SQL = SQL + "Local," + Chr(13)
                        SQL = SQL + "TipoEntrada," + Chr(13)
                        SQL = SQL + "TipoRecebimento," + Chr(13)
                        SQL = SQL + "Valor," + Chr(13)
                        SQL = SQL + "ValorPago," + Chr(13)
                        SQL = SQL + "ValorJuros," + Chr(13)
                        SQL = SQL + "ValorDescontos," + Chr(13)
                        SQL = SQL + "Observacao," + Chr(13)
                        SQL = SQL + "Pedido," + Chr(13)
                        SQL = SQL + "NotasQuantidade," + Chr(13)
                        SQL = SQL + "NotasNumeracao," + Chr(13)
                        SQL = SQL + "Usuario," + Chr(13)
                        SQL = SQL + "LimiteDesconto," + Chr(13)
                        SQL = SQL + "DescontoConcedido)" + Chr(13)
                        SQL = SQL + "VALUES(" + Chr(13)
                        '********************************************************************************************************
                        UltRegistro = PSqlRegSeq("CartDocumento")
                        '********************************************************************************************************
                        SQL = SQL + AspTip + UltRegistro + AspTip + "," + Chr(13)         ' Registro
                        SQL = SQL + AspTip + TxtLoja + AspTip + "," + Chr(13)             ' Empresa
                        SQL = SQL + AspTip + "CV" + AspTip + "," + Chr(13)                ' Especie
                        SQL = SQL + AspTip + CvNumero + "-" + NumOut + AspTip + "," + Chr(13)  ' Numero
                        SQL = SQL + AspTip + "00" + AspTip + "," + Chr(13)                ' Parcial
                        SQL = SQL + AspTip + TblCli("Codigo") + AspTip + "," + Chr(13)    ' Devedor
                        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara
                        SQL = SQL + MascRetSql + "," + Chr(13)                            ' Emissao
                        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Vencimento: Mascara
                        SQL = SQL + MascRetSql + "," + Chr(13)                            ' Vencimento
                        SQL = SQL + "NULL" + "," + Chr(13)                                ' Pagamento
                        SQL = SQL + AspTip + "0000" + AspTip + "," + Chr(13)              ' Associado
                        SQL = SQL + AspTip + TblCli("Local") + AspTip + "," + Chr(13)     ' Local
                        SQL = SQL + AspTip + CpoTipoEntrada + AspTip + "," + Chr(13)      ' TipoEntrada
                        SQL = SQL + AspTip + CpoTipoRecebimento + AspTip + "," + Chr(13)  ' TipoRecebimento
                        MascTip = "99999999#.##": MascCpo = CvValor: Mascara
                        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)             ' Valor
                        SQL = SQL + MSqlStr("0") + "," + Chr(13)                          ' ValorPago
                        SQL = SQL + MSqlStr("0") + "," + Chr(13)                          ' ValorJuros
                        SQL = SQL + MSqlStr("0") + "," + Chr(13)                          ' ValorDescontos
                        SQL = SQL + AspTip + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni) + Trim("  " + CvPlaca) + AspTip + "," + Chr(13) 'Observacao
                        SQL = SQL + "NULL" + "," + Chr(13)                                ' Pedido
                        SQL = SQL + AspTip + "1" + AspTip + "," + Chr(13)                 ' NotasQuantidade
                        SQL = SQL + AspTip + CvNumero + AspTip + "," + Chr(13)            ' NotasNumeracao
                        SQL = SQL + MSqlStr(UsuarioOracle) + "," + Chr(13)                ' Usuario
                        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Vencimento: Mascara
                        SQL = SQL + MascRetSql + "," + Chr(13)                            ' LimiteDesconto
                        SQL = SQL + MSqlStr("0") + ")"                                    ' DescontoConcedido
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        Print #2, "INCLUIDO ...   Registro : " + UltRegistro + "   Devedor : " + TblCli("Codigo") + "   Loja : " + TxtLoja + "  Tipo Mov : " + CpoTipoEntrada + "   Emissão : " + MFormat(TxtDataBase, "##/##/####") + "   Vencimento : " + MFormat(Vencimento, "##/##/####") + "  Valor R$ " + MFormat(CvValor, "99999#,##") + " Obs : " + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni)
                    Else
                       ' Me.Hide
                       ' MsgBox "DOCUMENTO JÁ EXISTE O DEVEDOR : " + TblCli("Codigo") + Chr(13) + Chr(13) + " DATA : " + TxtDataBase + " DOC : " + CpoDocumento + "-" + NumOut + Chr(13) + Chr(13) + "               NÃO IMPORTADO !!!!", vbExclamation, "REGISTRO DO CARTEIRA : " + TblCons("Registro")
                       ' Me.Show
                       ' DoEvents
                        '********************************************************************************************************
                        Print #2, "JÁ EXISTE ...  Registro : " + TblCons("Registro") + "   Devedor : " + TblCli("Codigo") + "   Loja : " + TxtLoja + "  Tipo Mov : " + CpoTipoEntrada + "   Emissão : " + MFormat(TxtDataBase, "##/##/####") + "   Vencimento : " + MFormat(Vencimento, "##/##/####") + "  Valor R$ " + MFormat(CvValor, "99999#,##") + " Obs : " + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni)
                    End If
                    Set TblCons = Nothing
                    Set TblCli = Nothing
                End If
                TT = CvNumero + "-" + NumOut
                Me.Caption = "D:" + TT + "   R:" + CStr(UltRegistro) + "   L:" + CStr(NLinIni): DoEvents
            Wend
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Max
            '********************************************************************************************************************
            Close #1
        End If
    Next Chk
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If ChkRecebimento.Value = 1 Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        Banco = "5" + Loja
        SQL = "SELECT Codigo,TipoRecebimento FROM CadLocCobranca WHERE Banco = " + MSqlStr(Banco)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           LocalCobr = TblCons("Codigo")
           TipoRecebimento = TblCons("TipoRecebimento")
        Else
           LocalCobr = "00"
           TipoRecebimento = "000"
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Termometro1.Value = 0
        Termometro1.Max = 99
        Termometro1.Min = 0
        Termometro1.Visible = True
        '****************************************************************************************************************************
        Titulo = Me.Caption
        '****************************************************************************************************************************
        Termometro2.Visible = True
        For Chk = 1 To 99
            NumOut = MFormat(Chk, "##")
            Arq = TxtCam + "OUT" + NumOut + ".TXT"
            '********************************************************************************************************************
            Termometro1.Value = Termometro1.Value + 1
            '********************************************************************************************************************
            If ArquivExiste(Arq) Then
                Termometro2.Value = 0
                Termometro2.Max = FileLen(Arq)
                Termometro2.Min = 0
                Termometro2.Value = 0
                NLinIni = 0
                OkData = False
                '********************************************************************************************************************
                Open Arq For Input Access Read Shared As #1
                '********************************************************************************************************************
                While Not (EOF(1))
                    Line Input #1, Wz
                    NLinIni = NLinIni + 1
                    If NLinIni = 8 Then
                       AA = A
                    End If
                    Termometro2.Value = Termometro2.Value + Len(Wz)
                    If Left$(Wz, 2) = "F " And Replace(Mid(Wz, 3, 10), "-", "/") = Format(TxtDataBase, "MM/DD/YYYY") Then OkData = True
                    If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") = Format(TxtDataBase, "MM/DD/YYYY") Then OkData = True
                    If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") <> Format(TxtDataBase, "MM/DD/YYYY") Then OkData = False
                    If Left(Wz, 7) = "1 CUPOM" Then Cupom = Mid(Wz, 11, 6)
                    If OkData = True And Left$(Wz, 2) = "F " Then
                        '************************************************************************************************************
                        CvCnpjCpf = Mid(Wz, 21, 14)
                        MascTip = "##############": MascCpo = CvCnpjCpf: Mascara: CvCnpjCpf = MascRet
                        CvDocumento = Mid(Wz, 35, 8)
                        MascTip = "######-##": MascCpo = CvDocumento: Mascara: CvDocumento = MascRet
                        CvValor = Val(Mid(Wz, 59, 12)) / 100
                        Emissao = MFormat(Mid(Wz, 43, 8), "##/##/####")
                        Vencimento = MFormat(Mid(Wz, 51, 8), "##/##/####")
                        '************************************************************************************************************
                        Cnpj = Mid(CvCnpjCpf, 1, 2) + "." + Mid(CvCnpjCpf, 3, 3) + "." + Mid(CvCnpjCpf, 6, 3) + "/" + Mid(CvCnpjCpf, 9, 4) + "-" + Mid(CvCnpjCpf, 13, 2)
                        Cpf = Mid(CvCnpjCpf, 4, 3) + "." + Mid(CvCnpjCpf, 7, 3) + "." + Mid(CvCnpjCpf, 10, 3) + "-" + Mid(CvCnpjCpf, 13, 2)
                        '************************************************************************************************************
                        SQL = "SELECT * FROM CadDestinatario "
                        SQL = SQL + " WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
                        Set TblCli = AbreTabela.SqlSELECT(SQL)
                        If TblCli.EOF Then
                            Set TblCli = Nothing
                            SQL = "SELECT * FROM CadDestinatario "
                            SQL = SQL + " WHERE  CnpjCpf = " + AspTip + Cpf + AspTip
                            Set TblCli = AbreTabela.SqlSELECT(SQL)
                            If TblCli.EOF Then
                               Set TblCli = Nothing
                               '****************************************************************************************************
                               GoTo 1000
                               '****************************************************************************************************
                            End If
                        End If
                        '************************************************************************************************************
                        SQL = "SELECT Registro,Valor FROM CartDocumento " + Chr(13)
                        SQL = SQL + " WHERE Devedor = " + MSqlStr(TblCli("Codigo")) + Chr(13)
                        SQL = SQL + " AND   Documento = " + MSqlStr(CvDocumento) + Chr(13)
                        SQL = SQL + " AND   Emissao = " + MSqlDat(Emissao) + Chr(13)
                        SQL = SQL + " AND   Vencimento = " + MSqlDat(Vencimento) + Chr(13)
                        SQL = SQL + " AND   Pagamento IS NULL"
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then
                           If MVal(CvValor) > TblCons("Valor") Then
                              Juros = MVal(CvValor) - TblCons("Valor")
                              Desc = 0
                           Else
                              Juros = 0
                              Desc = TblCons("Valor") - MVal(CvValor)
                           End If
                           '***********************************************************************************************************
                           If Desc = 0 Then
                               SQL = "UPDATE CartDocumento SET" + Chr(13)
                               SQL = SQL + " Local = " + MSqlStr(LocalCobr) + "," + Chr(13)
                               SQL = SQL + " TipoRecebimento = " + MSqlStr(TipoRecebimento) + "," + Chr(13)
                               SQL = SQL + " ValorPago = " + MSqlNum(CvValor) + "," + Chr(13)
                               SQL = SQL + " ValorJuros = " + MSqlNum(Juros) + "," + Chr(13)
                               SQL = SQL + " ValorDescontos = " + MSqlNum(Desc) + "," + Chr(13)
                               SQL = SQL + " Pagamento = " + MSqlDat(TxtDataBase) + Chr(13)
                               SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro"))
                               SQL = SQL + " AND   Observacao <> " + MSqlStr("BAIXA PARCIAL-PDV:" + NumOut + " LINHA:" + PFormat(NLinIni, "######"))
                               AbreTabela.SqlSELECT (SQL)
                           Else
                               SQL = "SELECT Registro,Valor FROM CartDocumento " + Chr(13)
                               SQL = SQL + " WHERE Devedor = " + MSqlStr(TblCli("Codigo")) + Chr(13)
                               SQL = SQL + " AND   Documento = " + MSqlStr(CvDocumento) + Chr(13)
                               SQL = SQL + " AND   Emissao = " + MSqlDat(Emissao) + Chr(13)
                               SQL = SQL + " AND   Vencimento = " + MSqlDat(Vencimento) + Chr(13)
                               SQL = SQL + " AND   Observacao = " + MSqlStr("BAIXA PARCIAL-PDV:" + NumOut + " LINHA:" + PFormat(NLinIni, "######"))
                               Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                               If TblConsOk.EOF Then
                                   RegistroBase = TblCons("Registro")
                                   SQL = " SELECT MAX(Parcial) AS Parcial FROM CartDocumento " + Chr(13)
                                   SQL = SQL + " WHERE (Empresa,Especie,Documento) IN (SELECT Empresa,Especie,Documento FROM CartDocumento WHERE Registro = " + MSqlStr(RegistroBase) + ")"
                                   Set TblCons = AbreTabela.SqlSELECT(SQL)
                                   If IsNull(TblCons("Parcial")) Then
                                       Parcial = PFormat(1, "##")
                                   Else
                                       Parcial = PFormat(TblCons("Parcial") + 1, "##")
                                   End If
                                   '********************************************************************************************************
                                   Observacao = "BAIXA PARCIAL-PDV:" + NumOut + " LINHA:" + PFormat(NLinIni, "######")
                                   '********************************************************************************************************
                                   UltRegistro = PSqlRegSeq("CartDocumento")
                                   '********************************************************************************************************
                                   SQL = " INSERT INTO CartDocumento(" + Chr(13)
                                   SQL = SQL + " Registro         ," + Chr(13)
                                   SQL = SQL + " Empresa          ," + Chr(13)
                                   SQL = SQL + " Especie          ," + Chr(13)
                                   SQL = SQL + " Documento        ," + Chr(13)
                                   SQL = SQL + " Parcial          ," + Chr(13)
                                   SQL = SQL + " Emissao          ," + Chr(13)
                                   SQL = SQL + " Vencimento       ," + Chr(13)
                                   SQL = SQL + " Pagamento        ," + Chr(13)
                                   SQL = SQL + " Associado        ," + Chr(13)
                                   SQL = SQL + " Local            ," + Chr(13)
                                   SQL = SQL + " TipoEntrada      ," + Chr(13)
                                   SQL = SQL + " TipoRecebimento  ," + Chr(13)
                                   SQL = SQL + " Valor            ," + Chr(13)
                                   SQL = SQL + " ValorPago        ," + Chr(13)
                                   SQL = SQL + " ValorJuros       ," + Chr(13)
                                   SQL = SQL + " ValorDescontos   ," + Chr(13)
                                   SQL = SQL + " Observacao       ," + Chr(13)
                                   SQL = SQL + " Pedido           ," + Chr(13)
                                   SQL = SQL + " RemessaBanco     ," + Chr(13)
                                   SQL = SQL + " RemessaAgencia   ," + Chr(13)
                                   SQL = SQL + " RemessaData      ," + Chr(13)
                                   SQL = SQL + " RemessaOk        ," + Chr(13)
                                   SQL = SQL + " RetornoData      ," + Chr(13)
                                   SQL = SQL + " NotasQuantidade  ," + Chr(13)
                                   SQL = SQL + " NotasNumeracao   ," + Chr(13)
                                   SQL = SQL + " Barra            ," + Chr(13)
                                   SQL = SQL + " BarraLote        ," + Chr(13)
                                   SQL = SQL + " Boleto           ," + Chr(13)
                                   SQL = SQL + " Usuario          ," + Chr(13)
                                   SQL = SQL + " LimiteDesconto   ," + Chr(13)
                                   SQL = SQL + " DescontoConcedido," + Chr(13)
                                   SQL = SQL + " RemessaConta     ," + Chr(13)
                                   SQL = SQL + " Devedor          ," + Chr(13)
                                   SQL = SQL + " PagarOk          ," + Chr(13)
                                   SQL = SQL + " AnalisaDoOk      ," + Chr(13)
                                   SQL = SQL + " FinanceiroOk     ," + Chr(13)
                                   SQL = SQL + " FinanceiroBx     ," + Chr(13)
                                   SQL = SQL + " BCoDescData      ," + Chr(13)
                                   SQL = SQL + " Financeiro       )" + Chr(13)
                                   SQL = SQL + " SELECT            " + Chr(13)
                                   SQL = SQL + MSqlStr(UltRegistro) + "," + Chr(13)
                                   SQL = SQL + " Empresa          ," + Chr(13)
                                   SQL = SQL + " Especie          ," + Chr(13)
                                   SQL = SQL + " Documento        ," + Chr(13)
                                   SQL = SQL + " Parcial          ," + Chr(13)
                                   SQL = SQL + " Emissao          ," + Chr(13)
                                   SQL = SQL + " Vencimento       ," + Chr(13)
                                   SQL = SQL + " Pagamento        ," + Chr(13)
                                   SQL = SQL + " Associado        ," + Chr(13)
                                   SQL = SQL + " Local            ," + Chr(13)
                                   SQL = SQL + " TipoEntrada      ," + Chr(13)
                                   SQL = SQL + " TipoRecebimento  ," + Chr(13)
                                   SQL = SQL + MSqlNum(Desc) + "," + Chr(13)
                                   SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                   SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                   SQL = SQL + MSqlNum(0) + "," + Chr(13)
                                   SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)
                                   SQL = SQL + " Pedido           ," + Chr(13)
                                   SQL = SQL + " RemessaBanco     ," + Chr(13)
                                   SQL = SQL + " RemessaAgencia   ," + Chr(13)
                                   SQL = SQL + " RemessaData      ," + Chr(13)
                                   SQL = SQL + " RemessaOk        ," + Chr(13)
                                   SQL = SQL + " RetornoData      ," + Chr(13)
                                   SQL = SQL + " NotasQuantidade  ," + Chr(13)
                                   SQL = SQL + " NotasNumeracao   ," + Chr(13)
                                   SQL = SQL + " Barra            ," + Chr(13)
                                   SQL = SQL + " BarraLote        ," + Chr(13)
                                   SQL = SQL + " Boleto           ," + Chr(13)
                                   SQL = SQL + " Usuario          ," + Chr(13)
                                   SQL = SQL + " LimiteDesconto   ," + Chr(13)
                                   SQL = SQL + " DescontoConcedido," + Chr(13)
                                   SQL = SQL + " RemessaConta     ," + Chr(13)
                                   SQL = SQL + " Devedor          ," + Chr(13)
                                   SQL = SQL + " PagarOk          ," + Chr(13)
                                   SQL = SQL + " AnalisaDoOk      ," + Chr(13)
                                   SQL = SQL + " FinanceiroOk     ," + Chr(13)
                                   SQL = SQL + " FinanceiroBx     ," + Chr(13)
                                   SQL = SQL + " BCoDescData      ," + Chr(13)
                                   SQL = SQL + " Financeiro       " + Chr(13)
                                   SQL = SQL + " FROM CartDocumento"
                                   SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroBase)
                                   AbreTabela.SqlSELECT (SQL)
                                   '********************************************************************************************************
                                   QtdDoc = QtdDoc + 1
                                   Print #2, "INCLUIDO ...   Registro : " + UltRegistro + "   Devedor : " + TblCli("Codigo") + "   Loja : " + TxtLoja + "  Tipo Mov : " + CpoTipoEntrada + "   Emissão : " + MFormat(TxtDataBase, "##/##/####") + "   Vencimento : " + MFormat(Vencimento, "##/##/####") + "  Valor R$ " + MFormat(Desc, "99999#,##") + " Obs : " + "CHECKOUT:" + Arq + " LINHA:" + CStr(NLinIni)
                                   '********************************************************************************************************
                                   SQL = "UPDATE CartDocumento SET" + Chr(13)
                                   SQL = SQL + " Parcial = " + MSqlStr(Parcial) + "," + Chr(13)
                                   SQL = SQL + " Local = " + MSqlStr(LocalCobr) + "," + Chr(13)
                                   SQL = SQL + " TipoRecebimento = " + MSqlStr(TipoRecebimento) + "," + Chr(13)
                                   SQL = SQL + " Valor = " + MSqlNum(CvValor) + "," + Chr(13)
                                   SQL = SQL + " ValorPago = " + MSqlNum(CvValor) + "," + Chr(13)
                                   SQL = SQL + " ValorJuros = " + MSqlNum(0) + "," + Chr(13)
                                   SQL = SQL + " ValorDescontos = " + MSqlNum(0) + "," + Chr(13)
                                   SQL = SQL + " Pagamento = " + MSqlDat(TxtDataBase) + Chr(13)
                                   SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroBase)
                                   AbreTabela.SqlSELECT (SQL)
                               End If
                               Set TblConsOk = Nothing
                           End If
                           '************************************************************************************************************
                           Me.Caption = "D:" + CvDocumento + "   R:" + CStr(RegistroBase) + "   L:" + CStr(NLinIni): DoEvents
                           '************************************************************************************************************
                       End If
                       Set TblCons = Nothing
                       Set TblCli = Nothing
                    End If
                    
1000
                    
                Wend
                '********************************************************************************************************************
                Termometro2.Value = Termometro2.Max: DoEvents
                '********************************************************************************************************************
                Close #1
            End If
        Next Chk
     End If
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Valores ...": DoEvents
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
    RetVal = Shell("NotePad C:\LINNER\CartDocumentoRx.Log", vbMaximizedFocus)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
2000
    Screen.MousePointer = 0
    Termometro1.Visible = False
    Termometro2.Visible = False
    Me.Caption = Titulo
    Me.Hide
    If QtdDoc <> 0 Then
        MsgBox "IMPORTADOS " + CStr(QtdDoc) + " DOCUMENTOS ...", vbExclamation, "Atenção!!! "
    Else
        MsgBox "NÃO IMPORTOU NENHUM DOCUMENTO NESTA OPERAÇÃO ...", vbCritical, "Atenção!!! "
    End If
    Unload Me
    Exit Sub
End Sub
Private Sub TxtLoja_GotFocus()
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    If Len(TxtLoja) <> 0 Then
        MascTip = "##": MascCpo = TxtLoja: Mascara: TxtLoja = MascRet
    End If
End Sub
Private Sub TxtDataBase_GotFocus()
    TxtDataBase.SelStart = 0
    TxtDataBase.SelLength = Len(TxtDataBase)
    TxtDataBase.BackColor = &H80000016
End Sub
Private Sub TxtDataBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBase_LostFocus()
    TxtDataBase.BackColor = &H80000005
    If Len(TxtDataBase) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara: TxtDataBase = MascRet
    End If
End Sub
Private Sub TxtCam_GotFocus()
    TxtCam.SelStart = 0
    TxtCam.SelLength = Len(TxtCam)
    TxtCam.BackColor = &H80000016
End Sub
Private Sub TxtCam_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCam_LostFocus()
    TxtCam.BackColor = &H80000005
    If Mid(TxtCam, 3, 1) <> "\" Then TxtCam.SetFocus
    If Right(TxtCam, 1) <> "\" Then TxtCam.SetFocus
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
