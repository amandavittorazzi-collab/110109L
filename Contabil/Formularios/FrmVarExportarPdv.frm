VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarExportarPdv 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exportação completa para PDV"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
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
   Icon            =   "FrmVarExportarPdv.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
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
      Begin VB.CheckBox ChkCobDoc 
         Caption         =   "Clientes Gerais e Cheques  em Aberto e Cobrança"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   400
         TabIndex        =   7
         Top             =   2130
         Visible         =   0   'False
         Width           =   4995
      End
      Begin VB.CheckBox ChkCarteira 
         Caption         =   "Exportar Documentos em Aberto do Contas a Receber"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   400
         TabIndex        =   8
         Top             =   2550
         Visible         =   0   'False
         Width           =   4995
      End
      Begin VB.CommandButton CmdCarteira 
         Caption         =   "&Buscar Documentos do Carteira"
         Height          =   800
         Left            =   480
         Picture         =   "FrmVarExportarPdv.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Buscar Documentos do Carteira"
         Top             =   5310
         Width           =   3500
      End
      Begin VB.TextBox TxtArqCam 
         Height          =   315
         Left            =   400
         TabIndex        =   10
         Top             =   3315
         Width           =   6000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   800
         Left            =   7500
         Picture         =   "FrmVarExportarPdv.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   5310
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   800
         Left            =   3990
         Picture         =   "FrmVarExportarPdv.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   5310
         Width           =   3500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1485
         Left            =   400
         TabIndex        =   1
         Top             =   360
         Width           =   6000
         _Version        =   65536
         _ExtentX        =   10583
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
            Left            =   3400
            TabIndex        =   4
            Top             =   750
            Width           =   630
            _Version        =   65536
            _ExtentX        =   1111
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "GZ"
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
            Index           =   0
            Left            =   250
            TabIndex        =   5
            Top             =   1000
            Width           =   1890
            _Version        =   65536
            _ExtentX        =   3334
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Tecnix/Betasys - Plu"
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
            Left            =   3400
            TabIndex        =   6
            Top             =   1000
            Width           =   1800
            _Version        =   65536
            _ExtentX        =   3175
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
            Index           =   3
            Left            =   250
            TabIndex        =   3
            Top             =   750
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   353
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
            Caption         =   "Este programa gera os arquivos para o PDV"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   285
            Left            =   510
            TabIndex        =   2
            Top             =   270
            Width           =   5025
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   400
         Top             =   4140
         Visible         =   0   'False
         Width           =   6000
         _ExtentX        =   10583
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
         Picture         =   "FrmVarExportarPdv.frx":1D68
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblNome 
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
         Left            =   7380
         TabIndex        =   14
         Top             =   4500
         Width           =   3075
      End
      Begin VB.Label LblArqProd 
         AutoSize        =   -1  'True
         Caption         =   "Caminho para os  Arquivos de Pdv :"
         Height          =   210
         Left            =   400
         TabIndex        =   9
         Top             =   3120
         Width           =   2925
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3180
         Left            =   7380
         Picture         =   "FrmVarExportarPdv.frx":1D84
         Stretch         =   -1  'True
         Top             =   1110
         Width           =   3030
      End
   End
End
Attribute VB_Name = "FrmVarExportarPdv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SairOk As Boolean
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    ServerOk = "OK"
    OpcaoOk = False
    OptMarca(0).Value = False
    OptMarca(1).Value = False
    TxtArqCam = UCase("F:\CHEQUES\")
    On Error GoTo 1000
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqCam = UCase(WW)
1000
    Close 1
    SairOk = False
End Sub
Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    '*********************************************************************************************************************************
    If Index = 0 Then
       ChkCobDoc.Value = 1
       ChkCobDoc.Visible = True
       ChkCarteira.Value = 1
       ChkCarteira.Visible = True
    End If
    If Index = 1 Then
        ChkCobDoc.Value = 1
        ChkCobDoc.Visible = False
        ChkCarteira.Value = 0
        ChkCarteira.Visible = False
    End If
    If Index = 2 Then
        ChkCobDoc.Value = 1
        ChkCobDoc.Visible = False
        ChkCarteira.Value = 0
        ChkCarteira.Visible = False
    End If
    If Index = 3 Then
        ChkCobDoc.Value = 1
        ChkCobDoc.Visible = False
        ChkCarteira.Value = 0
        ChkCarteira.Visible = False
    End If
    '*********************************************************************************************************************************
    If Index = 0 Then
        LblArqProd.Visible = True
        TxtArqCam.Visible = True
    End If
    If Index = 1 Then
        LblArqProd.Visible = True
        TxtArqCam.Visible = True
    End If
    If Index = 2 Then
        LblArqProd.Visible = False
        TxtArqCam.Visible = False
    End If
    If Index = 3 Then
        LblArqProd.Visible = False
        TxtArqCam.Visible = False
    End If
    '*********************************************************************************************************************************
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
    If Right(TxtArqCam, 1) <> "\" Then TxtArqCam.SetFocus
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Close 1
End Sub
Private Sub CmdCarteira_Click()
    If OptMarca(0).Value = False And OptMarca(1).Value = False And OptMarca(2).Value = False And OptMarca(3).Value = False Then
        Me.Hide
        MsgBox "Selecione uma Marca de Equipamento", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        Exit Sub
    End If
    FrmCartCobrancaTx.Show
    SairOk = True
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    '*********************************************************************************************************************************
    If OptMarca(0).Value = False And OptMarca(1).Value = False And OptMarca(2).Value = False And OptMarca(3).Value = False Then
        Me.Hide
        MsgBox "Selecione O Fabricante da Frente de Caixa", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        Exit Sub
    End If
    '*********************************************************************************************************************************
    FraImprimir.Enabled = False
    CmdCarteira.Enabled = False
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '*********************************************************************************************************************************
    If OptMarca(0).Value = True Then ExportarTec: Unload Me: SairOk = True: Exit Sub
    If OptMarca(1).Value = True Then ExportarGz: Unload Me: SairOk = True: Exit Sub
    If OptMarca(2).Value = True Then ExportarEconect: Unload Me: SairOk = True: Exit Sub
    If OptMarca(3).Value = True Then ExportarBR500: Unload Me: SairOk = True: Exit Sub
    '*********************************************************************************************************************************
End Sub
Private Sub ExportarTec()
    '*********************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*********************************************************************************************************************************
    If ChkCobDoc.Value = 1 Then
        Dim TblConsCli As Recordset
        Dim TblCons2 As Recordset
        Dim TblCons3 As Recordset
        '*********************************************************************************************************************************
        Label1.Caption = "SELECIONANDO DOCUMENTOS DE CLIENTES"
        DoEvents
        '*********************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(C.Cartao,'0000000')) AS Cartao," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(C.CgcCpf,'00000000000000')) AS CgcCpf," + Chr(13)
        SQL = SQL + " C.Nome," + Chr(13)
        SQL = SQL + " T.Limite," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber1,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber1," + AspTip + "DDMMYY" + AspTip + ")) AS DataAber1," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber2,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber2," + AspTip + "DDMMYY" + AspTip + ")) AS DataAber2" + Chr(13)
        SQL = SQL + " FROM CadCliente C," + Chr(13)
        SQL = SQL + "      CadClienteTipo T" + Chr(13)
        SQL = SQL + " WHERE C.Tipo = T.Codigo" + Chr(13)
        SQL = SQL + " AND   C.CartaoAtivo = " + MSqlStr("X") + " " + Chr(13)
       'SQL = SQL + " AND   C.Cartao = '0000064'" + Chr(13)  ' TESTE
        SQL = SQL + " UNION ALL" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " TO_CHAR(C.Cartao,'0000000') AS Cartao," + Chr(13)
        SQL = SQL + " TO_CHAR(C.CgcCpf,'00000000000000') AS CgcCpf," + Chr(13)
        SQL = SQL + " C.Nome," + Chr(13)
        SQL = SQL + " T.Limite," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber1,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber1," + AspTip + "DDMMYY" + AspTip + ")) DataAber1," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber2,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber2," + AspTip + "DDMMYY" + AspTip + ")) DataAber2" + Chr(13)
        SQL = SQL + " FROM CadCliente C," + Chr(13)
        SQL = SQL + "      CadClienteTipo T" + Chr(13)
        SQL = SQL + " WHERE C.Tipo = T.Codigo" + Chr(13)
        SQL = SQL + " AND   C.CartaoAtivo IS NULL" + Chr(13)
       'SQL = SQL + " AND   C.Cartao = '0000064'" + Chr(13)  ' TESTE
        SQL = SQL + " AND EXISTS" + Chr(13)
        SQL = SQL + "           (SELECT 1" + Chr(13)
        SQL = SQL + "            FROM CobDoc D" + Chr(13)
        SQL = SQL + "            WHERE D.Cartao = C.Cartao" + Chr(13)
        SQL = SQL + "            AND D.Especie IN (" + MSqlStr(UCase("RB")) + "," + MSqlStr(UCase("DV")) + ")" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
        SQL = SQL + " UNION ALL" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " TO_CHAR(C.Cartao,'0000000') AS Cartao," + Chr(13)
        SQL = SQL + " TO_CHAR(C.CgcCpf,'00000000000000') AS CgcCpf," + Chr(13)
        SQL = SQL + " C.Nome," + Chr(13)
        SQL = SQL + " T.Limite," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber1,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber1," + AspTip + "DDMMYY" + AspTip + ")) DataAber1," + Chr(13)
        SQL = SQL + " DECODE(C.DataAber2,NULL," + AspTip + "000000" + AspTip + ",TO_CHAR(C.DataAber2," + AspTip + "DDMMYY" + AspTip + ")) DataAber2" + Chr(13)
        SQL = SQL + " FROM CadCliente C," + Chr(13)
        SQL = SQL + "      CadClienteTipo T" + Chr(13)
        SQL = SQL + " WHERE C.Tipo = T.Codigo" + Chr(13)
        SQL = SQL + " AND   C.CartaoAtivo IS NULL" + Chr(13)
       'SQL = SQL + " AND   C.Cartao = '0000064'" + Chr(13)  ' TESTE
        SQL = SQL + " AND EXISTS" + Chr(13)
        SQL = SQL + "           (SELECT 1" + Chr(13)
        SQL = SQL + "            FROM CobDoc D" + Chr(13)
        SQL = SQL + "            WHERE D.Cartao = C.Cartao" + Chr(13)
        SQL = SQL + "            AND   D.PagamentoFlag = " + MSqlStr(UCase("00000000")) + Chr(13)
        SQL = SQL + "            )" + Chr(13)
        SQL = SQL + " ORDER BY 1"
        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        '*********************************************************************************************************************************
        '*********************************************************************************************************************************
        Label1.Caption = "SELECIONANDO DOCUMENTOS RB E DV"
        DoEvents
        '*********************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(C.CgcCpf,'00000000000000')) AS CgcCpf," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(C.Cartao,'0000000')) AS Cartao" + Chr(13)
        SQL = SQL + " FROM CadCliente C" + Chr(13)
        SQL = SQL + " WHERE CartaoAtivo = " + MSqlStr("X") + "" + Chr(13)
        SQL = SQL + " UNION ALL" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " TO_CHAR(C.CgcCpf,'00000000000000') AS CgcCpf," + Chr(13)
        SQL = SQL + " TO_CHAR(C.Cartao,'0000000') AS Cartao" + Chr(13)
        SQL = SQL + " FROM CadCliente C" + Chr(13)
        SQL = SQL + " WHERE C.CartaoAtivo = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND EXISTS" + Chr(13)
        SQL = SQL + "           (SELECT 1" + Chr(13)
        SQL = SQL + "            FROM CobDoc D" + Chr(13)
        SQL = SQL + "            WHERE D.Cartao = C.Cartao" + Chr(13)
        SQL = SQL + "            AND D.Especie IN (" + MSqlStr(UCase("RB")) + "," + MSqlStr(UCase("DV")) + "," + MSqlStr(UCase("CO")) + ")" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
        SQL = SQL + " ORDER BY 1"
        Set TblCons2 = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************************
        Label1.Caption = "SELECIONANDO LIMITE"
        DoEvents
        '*********************************************************************************************************************************
        SQL = " SELECT TRIM(TO_CHAR(C.CgcCpf,'00000000000000')) AS CgcCpf," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(D.Documento,'00000000')) AS Documento," + Chr(13)
        SQL = SQL + " DECODE(D.Especie," + MSqlStr(UCase("RB")) + "," + AspTip + "R" + AspTip + "," + AspTip + "B" + AspTip + ") AS Especie," + Chr(13)
        SQL = SQL + " Pagamento," + Chr(13)
        SQL = SQL + " Liberacao" + Chr(13)
        SQL = SQL + " FROM CadCliente C," + Chr(13)
        SQL = SQL + " CobDoc D" + Chr(13)
        SQL = SQL + " WHERE C.Cartao = D.Cartao" + Chr(13)
        SQL = SQL + " AND D.Especie IN (" + MSqlStr(UCase("RB")) + "," + MSqlStr(UCase("DV")) + "," + MSqlStr(UCase("CO")) + ")" + Chr(13)
        SQL = SQL + " ORDER BY C.CgcCpf," + Chr(13)
        SQL = SQL + " D.Documento"
        Set TblCons3 = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************************
        Label1.Caption = "GERANDO CLIENTES.RND"
        DoEvents
        '*********************************************************************************************************************************
        Open TxtArqCam + "Clientes.Rnd" For Output As #1
        While Not (TblConsCli.EOF)
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************************
            SQL = "SELECT SUM(Valor)" + Chr(13)
            SQL = SQL + " AS V_Valor" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel = " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie IN (" + MSqlStr(UCase("CT")) + "," + MSqlStr(UCase("CH")) + "," + MSqlStr(UCase("DV")) + "," + MSqlStr(UCase("D1")) + "," + MSqlStr(UCase("CV")) + ")" + Chr(13)
            SQL = SQL + " AND Pagamento IS NULL"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            V_Valor = MVal(TblCons("V_Valor"))
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS V_Conta" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie = " + MSqlStr(UCase("RB")) + " "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            V_Conta = MVal(TblCons("V_Conta"))
            Set TblCons = Nothing
            If V_Conta > 0 Then
                V_ESpec1 = "S"
            Else
                V_ESpec1 = "N"
            End If
            '*********************************************************************************************************************************
            V_ESpec2 = "N"
            '*********************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS V_Conta" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie =  " + MSqlStr(UCase("DV")) + "" + Chr(13)
            SQL = SQL + " AND UPPER(Nome) NOT LIKE " + MSqlStr(UCase("Liberar%")) + Chr(13)
            SQL = SQL + " AND Pagamento IS NULL"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            V_Conta = MVal(TblCons("V_Conta"))
            Set TblCons = Nothing
            If V_Conta > 0 Then
                V_ESpec2 = "S"
            Else
                SQL = "SELECT COUNT(*)" + Chr(13)
                SQL = SQL + " AS V_Conta" + Chr(13)
                SQL = SQL + " FROM CobDoc" + Chr(13)
                SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
                SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
                SQL = SQL + " AND Especie = " + MSqlStr(UCase("DV")) + "" + Chr(13)
                SQL = SQL + " AND UPPER(Nome) NOT LIKE " + MSqlStr(UCase("Liberar%")) + Chr(13)
                SQL = SQL + " AND Pagamento IS NOT NULL" + Chr(13)
                MascTip$ = "##/##/####": MascCpo = "01/01/1990": Mascara
                SQL = SQL + " AND NVL(Liberacao, " + MascRetSql + ")> SYSDATE"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                V_Conta = MVal(TblCons("V_Conta"))
                Set TblCons = Nothing
                If V_Conta > 0 Then
                    V_ESpec2 = "S"
                Else
                    V_ESpec2 = "N"
                End If
            End If
             '*********************************************************************************************************************************
            SQL = "SELECT V.BloquearVenda," + Chr(13)
            SQL = SQL + " V.PeriodoAutorizado" + Chr(13)
            SQL = SQL + " FROM CadDestinatario D,VendaConceito V" + Chr(13)
            SQL = SQL + " WHERE D.Conceito = V.Codigo" + Chr(13)
            SQL = SQL + " AND   Trim(TO_CHAR(REPLACE(REPLACE(REPLACE(D.CnpjCpf,'.',''),'-',''),'/',''),'00000000000000')) = " + MSqlStr(Trim(TblConsCli("CgcCpf"))) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               If MNull(TblCons("BloquearVenda")) = "X" Then
                   V_ESpec2 = "S"
               End If
               Dia = Left(TblWorkEmp("Data"), 2)
               If Left(TblCons("PeriodoAutorizado"), 2) > Dia Or Right(TblCons("PeriodoAutorizado"), 2) < Dia Then
                  V_ESpec2 = "S"
               End If
            End If
            Set TblCons = Nothing
           '*********************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS Bloqueio" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie = " + MSqlStr(UCase("BV")) + " "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Bloqueio = MVal(TblCons("Bloqueio"))
            Set TblCons = Nothing
            If Bloqueio > 0 Then
                V_ESpec1 = "S"
                V_ESpec2 = "N"
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS Bloqueio" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie = " + MSqlStr(UCase("BQ")) + " "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Bloqueio = MVal(TblCons("Bloqueio"))
            Set TblCons = Nothing
            If Bloqueio > 0 Then
                V_ESpec1 = "S"
                V_ESpec2 = "S"
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            Print #1, Trim(TblConsCli("Cartao"));                                                  '001/007 - CARTAO
            Print #1, Trim(TblConsCli("CgcCpf"));                                                  '008/021 - CNPJCPF
            Print #1, Left(MNull(TblConsCli("Nome")) + Space(30), 30);                             '022/051 - NOME
            MascTip$ = "############": MascCpo = TblConsCli("Limite") * 100: Mascara
            Print #1, MascRet;                                                                     '052/063 - LIMITE
            MascTip$ = "############": MascCpo = V_Valor * 100: Mascara
            Print #1, MascRet;                                                                     '064/075 - SALDO ABERTO
            Print #1, V_ESpec1;                                                                    '076/076 - CH.ROUBADO
            Print #1, V_ESpec2;                                                                    '077/077 - CH.BLOQUEADO
            Print #1, Format(TblConsCli("DataAber1"), "DDMMYY");                                   '078/083 - ABERTURA CTA1
            Print #1, Format(TblConsCli("DataAber2"), "DDMMYY");                                   '084/089 - ABERTURA CTA2
            Print #1, " ";                                                                         '090/090 - CONSULTA SERASA
            Print #1, " ";                                                                         '091/091 - CONVENIO
            Print #1, "   "                                                                        '092/094 - DESCONTO AUTOMATICA
            TblConsCli.MoveNext
        Wend
        Close #1
        Label1.Caption = "GERANDO CLIENTES.NDX"
        DoEvents
        Open TxtArqCam + "Clientes.NdX" For Output As #1
        While Not (TblCons2.EOF)
            Print #1, Trim(TblCons2("CgcCpf"));
            Print #1, Trim(TblCons2("Cartao"))
            TblCons2.MoveNext
        Wend
        Close #1
        Label1.Caption = "GERANDO DOCTOS.BLQ"
        DoEvents
        Open TxtArqCam + "Doctos.Blq" For Output As #1
        While Not (TblCons3.EOF)
            'Especie DV
            If TblCons3("Especie") = "B" Then
                If IsNull(TblCons3("Pagamento")) Then
                    Print #1, Trim(TblCons3("CgcCpf"));
                    Print #1, Trim(TblCons3("Documento"));
                    Print #1, Trim(TblCons3("Especie"))
                Else
                    If Not (IsNull(TblCons3("Liberacao"))) Then
                        Dts = TblCons3("Liberacao")
                    Else
                        Dts = "01/01/2001"
                    End If
                    If CDate(Dts) > Date Then
                        Print #1, Trim(TblCons3("CgcCpf"));
                        Print #1, Trim(TblCons3("Documento"));
                        Print #1, Trim(TblCons3("Especie"))
                    End If
                End If
            Else
                Print #1, Trim(TblCons3("CgcCpf"));
                Print #1, Trim(TblCons3("Documento"));
                Print #1, Trim(TblCons3("Especie"))
            End If
            TblCons3.MoveNext
        Wend
        Close
        Set TblConsCli = Nothing
        Set TblCons2 = Nothing
        Set TblCons3 = Nothing
    End If
    '****************************************************************************************************************************
    If ChkCarteira.Value = 1 Then
        '*********************************************************************************************************************************
        SQL = " SELECT C.CnpjCpf AS CnpjCpf," + Chr(13)
        SQL = SQL + " D.Devedor AS Devedor," + Chr(13)
        SQL = SQL + " D.Registro AS Registro," + Chr(13)
        SQL = SQL + " D.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " D.Documento AS Documento," + Chr(13)
        SQL = SQL + " D.Especie AS Especie," + Chr(13)
        SQL = SQL + " NVL(D.Parcial,'00') AS Parcial," + Chr(13)
        SQL = SQL + " D.Emissao AS Emissao," + Chr(13)
        SQL = SQL + " D.Vencimento AS Vencimento," + Chr(13)
        SQL = SQL + " D.Valor AS Valor"
        SQL = SQL + " FROM CadDestinatario C,CartDocumento D" + Chr(13)
        SQL = SQL + " WHERE C.Codigo = D.Devedor" + Chr(13)
        SQL = SQL + " AND D.Pagamento IS NULL" + Chr(13)
        SQL = SQL + " ORDER BY C.CnpjCpf,D.Documento"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************************
        Label1.Caption = "GERANDO DOCTOS DOCSREC"
        DoEvents
        '*********************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '*********************************************************************************************************************************
        Open TxtArqCam + "DocsRec.Txt" For Output As #1
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '*************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '*************************************************************************************************************************
                Print #1, MFormat(TblCons("CnpjCpf"), "{##############}");       '001/014
                Print #1, Left(TblCons("Devedor"), 5);                           '015/020
                Print #1, MFormat(TblCons("Registro"), "{######}");              '021/026
                Print #1, TblCons("Empresa");                                    '027/028
                Print #1, TblCons("Especie");                                    '029/030
                Print #1, MFormat(TblCons("Documento"), "{########}");           '031/038
                Print #1, MLeftSt(TblCons("Parcial"), 2);                        '039/040
                Print #1, MFormat(TblCons("Emissao"), "{########}");             '041/048
                Print #1, MFormat(TblCons("Vencimento"), "{########}");          '049/056
                Print #1, MFormat(TblCons("Valor") * 100, "{############}")      '057/068
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        Close
    End If
    '*************************************************************************************************************************************
    Termometro.Visible = False
    '*************************************************************************************************************************************
    Close
    '*************************************************************************************************************************************
    Dim Sort As String
    '*************************************************************************************************************************************
    If ChkCobDoc.Value = 1 Then
        '*********************************************************************************************************************************
        Label1.Caption = "CLASSIFICANDO CLIENTES.RND"
        DoEvents
        '*********************************************************************************************************************************
        If ArquivExiste("F:\CHEQUES\CLIENTES.SOR") Then Kill "F:\CHEQUES\CLIENTES.SOR"
        '*********************************************************************************************************************************
        Sort = "F:\UTIL\SORTCOM.COM "
        Sort = Sort + "I 500 CRDELIM;"
        Sort = Sort + "S F:\CHEQUES\CLIENTES.RND;"
        Sort = Sort + "O F:\CHEQUES\CLIENTES.SOR;"
        Sort = Sort + "K 1,7;"
        Sort = Sort + "P0;"
        Sort = Sort + "G"
        '*********************************************************************************************************************************
        RetVal = Shell(Sort, vbMinimizedFocus)
        WhileArquivExiste ("F:\CHEQUES\CLIENTES.SOR")
        Kill "F:\CHEQUES\CLIENTES.RND"
        Name "F:\CHEQUES\CLIENTES.SOR" As "F:\CHEQUES\CLIENTES.RND"
        WhileArquivExiste ("F:\CHEQUES\CLIENTES.RND")
        '*********************************************************************************************************************************
        '*********************************************************************************************************************************
        Label1.Caption = "CLASSIFICANDO CLIENTES.NDX"
        DoEvents
        '*********************************************************************************************************************************
        If ArquivExiste("F:\CHEQUES\CLIENTES.SOX") Then Kill "F:\CHEQUES\CLIENTES.SOX"
        '*********************************************************************************************************************************
        Sort = "F:\UTIL\SORTCOM.COM "
        Sort = Sort + "I 500 CRDELIM;"
        Sort = Sort + "S F:\CHEQUES\CLIENTES.NDX;"
        Sort = Sort + "O F:\CHEQUES\CLIENTES.SOX;"
        Sort = Sort + "K 1,14;"
        Sort = Sort + "P0;"
        Sort = Sort + "G"
        '*********************************************************************************************************************************
        RetVal = Shell(Sort, vbMinimizedFocus)
        WhileArquivExiste ("F:\CHEQUES\CLIENTES.SOX")
        Kill "F:\CHEQUES\CLIENTES.NDX"
        Name "F:\CHEQUES\CLIENTES.SOX" As "F:\CHEQUES\CLIENTES.NDX"
        WhileArquivExiste ("F:\CHEQUES\CLIENTES.NDX")
        '*********************************************************************************************************************************
    End If
    '*************************************************************************************************************************************
    '*************************************************************************************************************************************
    '*************************************************************************************************************************************
    If ChkCarteira.Value = 1 Then
        '*********************************************************************************************************************************
        Label1.Caption = "CLASSIFICANDO DOCSREC.TXT"
        DoEvents
        '*********************************************************************************************************************************
        If ArquivExiste("F:\CHEQUES\CLIENTES.SOR") Then Kill "F:\CHEQUES\DOCSREC.SOR"
        '*********************************************************************************************************************************
        Sort = "F:\UTIL\SORTCOM.COM "
        Sort = Sort + "I 500 CRDELIM;"
        Sort = Sort + "S F:\CHEQUES\DOCSREC.TXT;"
        Sort = Sort + "O F:\CHEQUES\DOCSREC.SOR;"
        Sort = Sort + "K 1,14;"
        Sort = Sort + "P0;"
        Sort = Sort + "G"
        '*********************************************************************************************************************************
        RetVal = Shell(Sort, vbMinimizedFocus)
        WhileArquivExiste ("F:\CHEQUES\DOCSREC.SOR")
        Kill "F:\CHEQUES\DOCSREC.TXT"
        Name "F:\CHEQUES\DOCSREC.SOR" As "F:\CHEQUES\DOCSREC.TXT"
        WhileArquivExiste ("F:\CHEQUES\DOCSREC.TXT")
        '*********************************************************************************************************************************
        '*********************************************************************************************************************************
    End If
    '*************************************************************************************************************************************
    '*************************************************************************************************************************************
    '*************************************************************************************************************************************
    Screen.MousePointer = 0
    '*************************************************************************************************************************************
    Label1.Caption = "CONCLUIDO..."
    DoEvents
    '*********************************************************************************************************************************
End Sub
Private Sub ExportarGz()
    Dim AbertoQtd As Integer
    Dim Aberto As Double
    Dim AbertoChQtd As Integer
    Dim AbertoCh As Double
    Dim AbertoDvQtd As Integer
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Open TxtArqCam + "Clientes.Txt" For Output As #1
    '****************************************************************************************************************************
    Open TxtArqCam + "LimitPre.Txt" For Output As #2
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " C.Cartao AS Cartao," + Chr(13)
    SQL = SQL + " C.Nome AS Nome," + Chr(13)
    SQL = SQL + " C.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " C.Numero AS Numero," + Chr(13)
    SQL = SQL + " C.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " E.Nome AS Cidade," + Chr(13)
    SQL = SQL + " E.Uf AS Uf," + Chr(13)
    SQL = SQL + " C.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Fone AS Fone," + Chr(13)
    SQL = SQL + " C.CgcCpf AS CgcCpf," + Chr(13)
    SQL = SQL + " C.Rg AS Rg," + Chr(13)
    SQL = SQL + " C.Nascimento AS Nascimento," + Chr(13)
    SQL = SQL + " T.Limite AS Limite," + Chr(13)
    SQL = SQL + " C.Observacao AS Observacao" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadCliente C,Cep E,CadclienteTipo T" + Chr(13)
    SQL = SQL + " WHERE C.Cartao > '0000000'" + Chr(13)
    SQL = SQL + " AND   C.Cep = E.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY C.Cartao"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsCli = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCli.EOF) Then
       TblConsCli.MoveFirst
       While Not (TblConsCli.EOF)
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            LblNome = TblConsCli("Cartao") + "-" + TblConsCli("Nome")
            DoEvents
            '****************************************************************************************************************************
            If IsNull(TblConsCli("Nascimento")) Then
               Nascimento = "00000000"
            Else
               Nascimento = Format(TblConsCli("Nascimento"), "YYYYMMDD")
            End If
            '****************************************************************************************************************************
            SQL = " SELECT Max(Emissao) AS UltCompra FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao"))
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblConDoc("UltCompra")) Then
               UltCompra = "00000000"
            Else
               UltCompra = Format(TblConDoc("UltCompra"), "YYYYMMDD")
            End If
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT SUM(Valor) AS UltCompraVr FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND Emissao In (SELECT Max(Emissao) FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + ")"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            UltCompraVr = MVal(TblConDoc("UltCompraVr"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoQtd, SUM(Valor) AS Aberto FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND  Pagamentoflag = '00000000' AND Especie NOT IN ('CH','DV','D1')"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoQtd = MVal(TblConDoc("AbertoQtd"))
            Aberto = MVal(TblConDoc("Aberto"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoChQtd, SUM(Valor) AS AbertoCh FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND  Pagamentoflag = '00000000' AND Especie IN ('CH','DV','D1')"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoChQtd = MVal(TblConDoc("AbertoChQtd"))
            AbertoCh = MVal(TblConDoc("AbertoCh"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoDvQtd FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND  Pagamentoflag = '00000000' AND Especie = " + MSqlStr(UCase("DV"))
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoDvQtd = MVal(TblConDoc("AbertoDvQtd"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            Situacao = "L"
            If MVal(Aberto) + MVal(AbertoCh) > TblConsCli("Limite") Then Situacao = "B"
            If AbertoDvQtd > 0 Then Situacao = "N"
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS Bloqueio" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie = " + MSqlStr(UCase("BV")) + " "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Bloqueio = MVal(TblCons("Bloqueio"))
            Set TblCons = Nothing
            If Bloqueio > 0 Then
                Situacao = "B"
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            SQL = "SELECT V.BloquearVenda," + Chr(13)
            SQL = SQL + " V.PeriodoAutorizado," + Chr(13)
            SQL = SQL + " D.Conceito" + Chr(13)
            SQL = SQL + " FROM CadDestinatario D,VendaConceito V" + Chr(13)
            SQL = SQL + " WHERE D.Conceito = V.Codigo" + Chr(13)
            SQL = SQL + " AND   Trim(TO_CHAR(REPLACE(REPLACE(REPLACE(D.CnpjCpf,'.',''),'-',''),'/',''),'00000000000000')) = " + MSqlStr(Trim(TblConsCli("CgcCpf"))) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               If MNull(TblCons("BloquearVenda")) = "X" Then
                   Situacao = "B"
               End If
               Dia = Left(TblWorkEmp("Data"), 2)
               Conceito = TblCons("Conceito")
               If Left(TblCons("PeriodoAutorizado"), 2) > Dia Or Right(TblCons("PeriodoAutorizado"), 2) < Dia Then
                  Situacao = "B"
               End If
            End If
            Set TblCons = Nothing
           '*********************************************************************************************************************************
            Print #1, MLimpaCpo(TblConsCli("Cartao"), 16, True, , "Z");                                                  '001/016 - Codigo
            Print #1, MLimpaCpo(TblConsCli("Nome"), 50, False, , "E");                                                   '017/066 - Nome
            Print #1, MLimpaCpo(MNull(TblConsCli("Endereco")) + " " + MNull(TblConsCli("Numero")), 60, False, , "E");    '067/126 - Endereco
            Print #1, MLimpaCpo(MNull(TblConsCli("Bairro")), 30, False, , "E");                                          '127/156 - Bairro
            Print #1, MLimpaCpo(TblConsCli("Cidade"), 30, False, , "E");                                                 '157/186 - Cidade
            Print #1, MLimpaCpo(TblConsCli("Uf"), 2, False, , "E");                                                      '187/188 - Uf
            Print #1, MLimpaCpo(TblConsCli("Cep"), 8, True, , "Z");                                                      '189/196 - Cep
            Print #1, MLimpaCpo(MNull(TblConsCli("Fone")), 15, False, , "E");                                            '197/211 - Fone
            Print #1, MLimpaCpo(FormatCnpjCpf(TblConsCli("CgcCpf")), 19, False, , "E");                                  '212/230 - CnpjCpf
            Print #1, Nascimento;                                                                                        '231/238 - Nascimento
            Print #1, UltCompra;                                                                                         '239/246 - Ultcompra
            Print #1, Situacao;                                                                                          '247/247 - Situacao-L/B/N
            Print #1, MFormat(TblConsCli("Limite") * 100, String(12, "#"));                                              '248/259 - Limite
            Print #1, MFormat(Aberto * 100, String(12, "#"));                                                            '260/271 - Aberto
            Print #1, "0000";                                                                                            '272/275 - %Desconto
            Print #1, "NN";                                                                                              '276/277 - Convenios
            If InStr(TblConsCli("Observacao"), "SISTEMA DE CARTEIRA") <> 0 Then
               Print #1, "S";                                                                                            '278/278 - Convenios
            Else
               Print #1, "N";
            End If
            Print #1, Space(80);                                                                                         '279/358 - Mensagem
            Print #1, MFormat(TblConsCli("Limite") * 100, String(12, "#"));                                              '359/370 - LimiteTotal
            Print #1, "999999";                                                                                          '371/376 - Qtdcheques
            Print #1, MFormat(AbertoCh * 100, String(12, "#"));                                                          '377/388 - AbertoCh
            Print #1, MFormat(AbertoChQtd, String(6, "#"));                                                              '389/394 - AbertoChQtd
            Print #1, MLimpaCpo(TblConsCli("Cartao"), 80, True, , "Z");                                                  '395/474 - Filler
            Print #1, String(40, " ");                                                                                   '475/514 - Filler
            Print #1, MLimpaCpo(MNull(TblConsCli("Rg")), 25, False, , "E");                                              '515/539 - Rg
            Print #1, MFormat(0, String(9, "#"));                                                                        '540/548 - Pontuacao
            Print #1, String(12, " ");                                                                                   '549/560 - Filler
            Print #1, MFormat(UltCompraVr * 100, String(12, "#"));                                                       '561/572 - UltCompraVr
            Print #1, MFormat(0, String(12, "#"));                                                                       '573/584 - Saldo Recebimento
            Print #1, MFormat(AbertoQtd, String(6, "#"));                                                                '585/590 - AbertoQtd
            Print #1, String(90, " ");                                                                                   '591/680 - Finalizadores Bloqueados
            Print #1, "P" + PFormat(Conceito, "##");                                                                     '681/683 - Bloqueios
            Print #1, String(15, " ");                                                                                   '684/698 - Fantasia
            Print #1, String(20, " ")                                                                                    '699/718 - Senha
            '****************************************************************************************************************************
            Print #2, MLimpaCpo(FormatCnpjCpf(TblConsCli("CgcCpf")), 19, False, , "E");                                  '001/019 - CnpjCpf
            Print #2, MFormat(AbertoCh * 100, String(12, "#"));                                                          '020/031 - AbertoCh
            Print #2, MFormat(AbertoChQtd, String(4, "#"))                                                               '032/035 - AbertoChQtd
            '****************************************************************************************************************************
            Set TblConDoc = Nothing
            TblConsCli.MoveNext
        Wend
    End If
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ExportarEconect()
    Dim DataHora As String
    DataHora = "TO_DATE ('" + Format(Date, "DD/MM/YYYY") + " " + CStr(Time) + "','DD/MM/RRRR HH24:MI:SS')"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    SQL = " UPDATE " + CaminhoCliente + ".TB_BDCOMUM_CONTROLE SET" + Chr(13)
    SQL = SQL + " SITUACAO_IMP = " + MSqlNum(11) + "," + Chr(13)
    SQL = SQL + " DATA_HORA_IMP = SYSDATE" + "," + Chr(13)
    SQL = SQL + " IMPORTACAO_TOTAL = 0," + Chr(13)
    SQL = SQL + " SITUACAO_APOS_IMP = " + MSqlNum(12)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = 100
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando : TB_BDC_CLIENTE ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = " TRUNCATE TABLE " + CaminhoCliente + ".TB_BDC_CLIENTE"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 30
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + CaminhoCliente + ".TB_BDC_CLIENTE" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " ROWNUM," + Chr(13)                                                                                'ID_BDCOMUM
    SQL = SQL + " '0'," + Chr(13)                                                                                   'IND_IMPORTACAO
    SQL = SQL + DataHora + "," + Chr(13)                                                                            'DAT_ATUALIZACAO
    SQL = SQL + " C.CARTAO," + Chr(13)                                                                              'CODIGO_CLIENTE
    SQL = SQL + " C.CGCCPF," + Chr(13)                                                                              'CPF
    SQL = SQL + " '00000000000000'," + Chr(13)                                                                      'INSC_ESTADUAL
    SQL = SQL + " V.LIBERADO," + Chr(13)                                                                            'SITUACAO
    SQL = SQL + " '0'," + Chr(13)                                                                                   'TIPO_CLIENTE
    SQL = SQL + " NVL(C.NOME,'NÃO CADASTRADO')," + Chr(13)                                                          'NOME
    SQL = SQL + " SUBSTR(NVL(C.ENDERECO,' '),1,40)," + Chr(13)                                                      'ENDERECO
    SQL = SQL + " SUBSTR(E.NOME,1,20)," + Chr(13)                                                                   'CIDADE
    SQL = SQL + " SUBSTR(NVL(C.BAIRRO,' '),1,20)," + Chr(13)                                                        'BAIRRO
    SQL = SQL + " E.UF," + Chr(13)                                                                                  'ESTADO
    SQL = SQL + " C.CEP," + Chr(13)                                                                                 'CEP
    SQL = SQL + " L.LIMITE," + Chr(13)                                                                              'LIMITE
    SQL = SQL + " S.SALDO," + Chr(13)                                                                               'ACUMULADO
    SQL = SQL + " '0'," + Chr(13)                                                                                   'NIVEL_PRECO
    SQL = SQL + " V.LIBERADO," + Chr(13)                                                                            'LISTA_NEGRA
    SQL = SQL + " '0'," + Chr(13)                                                                                   'EXIBE_MSG
    SQL = SQL + " V.LIBERADO," + Chr(13)                                                                            'MENSAGEM
    SQL = SQL + " '1'," + Chr(13)                                                                                   'CONSULTA_SERASA
    SQL = SQL + " NVL(C.HISTORICO,' ')" + Chr(13)                                                                   'INFORMACOES_CREDITO
    SQL = SQL + " FROM  CADCLIENTE C," + Chr(13)
    SQL = SQL + "       CEP E," + Chr(13)
    SQL = SQL + "       CADCLIENTETIPO L," + Chr(13)
    SQL = SQL + "      (SELECT Cartao,'0'  AS Liberado" + Chr(13)
    SQL = SQL + "       FROM CadCliente" + Chr(13)
    SQL = SQL + "       WHERE CartaoAtivo = 'X'" + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       SELECT Cartao,'0'" + Chr(13)
    SQL = SQL + "       FROM CobDoc" + Chr(13)
    SQL = SQL + "       WHERE PagamentoFlag = '00000000'" + Chr(13)
    SQL = SQL + "       AND   UPPER(Nome) NOT LIKE UPPER('Liberar%')" + Chr(13)
    SQL = SQL + "       AND   NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE" + Chr(13)
    SQL = SQL + "       AND   Especie IN ('DV','RB','BQ','BV')" + Chr(13)
    SQL = SQL + "       GROUP BY Cartao" + Chr(13)
    SQL = SQL + "       UNION" + Chr(13)
    SQL = SQL + "       SELECT Cartao,'1' AS Liberado" + Chr(13)
    SQL = SQL + "       FROM CobDoc" + Chr(13)
    SQL = SQL + "       WHERE PagamentoFlag = '00000000'" + Chr(13)
    SQL = SQL + "       AND   UPPER(Nome) NOT LIKE UPPER('Liberar%')" + Chr(13)
    SQL = SQL + "       AND   NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE" + Chr(13)
    SQL = SQL + "       AND   Especie IN  ('DV','RB','BQ','BV')" + Chr(13)
    SQL = SQL + "       GROUP BY Cartao) V," + Chr(13)
    SQL = SQL + "      (SELECT Cartao,0 AS Saldo" + Chr(13)
    SQL = SQL + "       FROM   CadCliente" + Chr(13)
    SQL = SQL + "       WHERE  CartaoAtivo = 'X'" + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       SELECT Cartao,0" + Chr(13)
    SQL = SQL + "       FROM   CobDoc" + Chr(13)
    SQL = SQL + "       WHERE  PagamentoFlag = '00000000'" + Chr(13)
    SQL = SQL + "       AND    NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE" + Chr(13)
    SQL = SQL + "       GROUP BY Cartao" + Chr(13)
    SQL = SQL + "       UNION" + Chr(13)
    SQL = SQL + "       SELECT Cartao,Sum(Valor)" + Chr(13)
    SQL = SQL + "       FROM   CobDoc" + Chr(13)
    SQL = SQL + "       WHERE  PagamentoFlag = '00000000'" + Chr(13)
    SQL = SQL + "       AND    NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE" + Chr(13)
    SQL = SQL + "       GROUP BY Cartao) S" + Chr(13)
    SQL = SQL + " WHERE C.CEP  = E.CODIGO" + Chr(13)
    SQL = SQL + " AND   C.TIPO = L.CODIGO" + Chr(13)
    SQL = SQL + " AND   C.CARTAO = V.CARTAO" + Chr(13)
    SQL = SQL + " AND   C.CARTAO = S.CARTAO" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 30
    '****************************************************************************************************************************
    SQL = " TRUNCATE TABLE " + CaminhoCliente + ".TB_BDC_CONVENIADO"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + CaminhoCliente + ".TB_BDC_CONVENIADO" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " ROWNUM," + Chr(13)
    SQL = SQL + " 0," + Chr(13)
    SQL = SQL + " TO_DATE ('30/11/2009 11:54:43','DD/MM/RRRR HH24:MI:SS')," + Chr(13)
    SQL = SQL + " TO_NUMBER(REPLACE(D.VINCULO,'-','')) AS VINCULO," + Chr(13)
    SQL = SQL + " TO_NUMBER(REPLACE(D.CODIGO,'-','')) AS CODIGO," + Chr(13)
    SQL = SQL + " DECODE(V.BLOQUEARVENDA,'X',1,0) AS LIBERADO," + Chr(13)
    SQL = SQL + " NVL(D.NOME,'NÃO CADASTRADO') AS NOME ," + Chr(13)
    SQL = SQL + " SUBSTR(NVL(D.ENDERECO,' '),1,40) AS ENDERECO," + Chr(13)
    SQL = SQL + " L.LIMITE," + Chr(13)
    SQL = SQL + " NVL(S.SALDO,0)," + Chr(13)
    SQL = SQL + " 0 AS DESCONTO," + Chr(13)
    SQL = SQL + " ' ' AS SENHA" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CADDESTINATARIO D," + Chr(13)
    SQL = SQL + " CADCLIENTETIPO L," + Chr(13)
    SQL = SQL + " VENDACONCEITO V," + Chr(13)
    SQL = SQL + " (SELECT DEVEDOR,SUM(VALOR) AS SALDO FROM CARTDOCUMENTO WHERE PAGAMENTO IS NULL GROUP BY DEVEDOR) S" + Chr(13)
    SQL = SQL + " WHERE D.CODIGO = S.DEVEDOR(+)" + Chr(13)
    SQL = SQL + " AND   D.CONDICAO2 = L.CODIGO" + Chr(13)
    SQL = SQL + " AND   D.CONCEITO = V.CODIGO" + Chr(13)
    SQL = SQL + " AND   D.TIPO IN ('03','10')" + Chr(13)
    SQL = SQL + " AND   D.CONCEITO <> '0'" + Chr(13)
    SQL = SQL + " AND   D.ATIVO = 'X'" + Chr(13)
    SQL = SQL + " AND   D.CONDICAO1 <> '00'" + Chr(13)
    SQL = SQL + " AND   D.CONDICAO2 <> '00'" + Chr(13)
    SQL = SQL + " AND   D.VINCULO IN (SELECT CODIGO FROM CADDESTINATARIO WHERE ATIVO = 'X')"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 30
    '****************************************************************************************************************************
    SQL = " TRUNCATE TABLE " + CaminhoCliente + ".TB_BDC_EMP_CONV"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + CaminhoCliente + ".TB_BDC_EMP_CONV" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " ROWNUM," + Chr(13)                                                'ID_BDCOMUM
    SQL = SQL + " 0," + Chr(13)                                                     'IND_IMPORTACAO
    SQL = SQL + " SYSDATE," + Chr(13)                                               'DAT_ATUALIZACAO
    SQL = SQL + " TO_NUMBER(REPLACE(D.CODIGO,'-','')) AS CODIGO," + Chr(13)         'CODIGO_CONVENIO
    SQL = SQL + " NVL(D.NOME,'NÃO CADASTRADO') AS NOME," + Chr(13)                  'NOME
    SQL = SQL + " DECODE(V.BLOQUEARVENDA,'X',1,0) AS SITUACAO," + Chr(13)           'SITUACAO
    SQL = SQL + " NVL(L.LIMITE,0) AS LIMITE," + Chr(13)                             'LIMITE
    SQL = SQL + " T.ACUMULADO," + Chr(13)                                           'ACUMULADO
    SQL = SQL + " 0" + Chr(13)                                                      'TIPO_CONVENIO
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CADDESTINATARIO D," + Chr(13)
    SQL = SQL + " CADCLIENTETIPO L," + Chr(13)
    SQL = SQL + " VENDACONCEITO V," + Chr(13)
    SQL = SQL + " (SELECT EMPRESA_CONVENIO AS CODIGO,SUM(ACUMULADO) AS ACUMULADO FROM  TB_BDC_CONVENIADO GROUP BY EMPRESA_CONVENIO) T" + Chr(13)
    SQL = SQL + " WHERE  D.CONDICAO2 = L.CODIGO" + Chr(13)
    SQL = SQL + " AND    D.CONCEITO = V.CODIGO" + Chr(13)
    SQL = SQL + " AND    TO_NUMBER(REPLACE(D.CODIGO,'-','')) IN (SELECT EMPRESA_CONVENIO FROM TB_BDC_CONVENIADO)" + Chr(13)
    SQL = SQL + " AND    T.CODIGO = TO_NUMBER(REPLACE(D.CODIGO,'-',''))"
    SQL = SQL + " AND    D.TIPO IN ('03','10')" + Chr(13)
    SQL = SQL + " AND    D.CONCEITO <> '0'" + Chr(13)
    SQL = SQL + " AND    D.ATIVO = 'X'" + Chr(13)
    SQL = SQL + " AND    D.CONDICAO1 <> '00'" + Chr(13)
    SQL = SQL + " AND    D.CONDICAO2 <> '00'" + Chr(13)
    SQL = SQL + " AND   D.VINCULO IN (SELECT CODIGO FROM CADDESTINATARIO WHERE ATIVO = 'X')"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Codigo_Convenio FROM " + CaminhoCliente + ".TB_BDC_EMP_CONV WHERE Situacao = 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = " UPDATE " + CaminhoCliente + ".TB_BDC_CONVENIADO SET Situacao = 1" + Chr(13)
            SQL = SQL + " WHERE  REPLACE(Trim(To_Char(Empresa_Convenio/10,'00000.0')),'.','-') " + Vinculo_Codigo(PFormat(TblCons("Codigo_Convenio"), "#####-#"), "CadDestinatario")
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE " + CaminhoCliente + ".TB_BDCOMUM_CONTROLE SET" + Chr(13)
    SQL = SQL + " SITUACAO_IMP = " + MSqlNum(12) + "," + Chr(13)
   'SQL = SQL + " DATA_HORA_IMP = " + DataHora + "," + Chr(13)
    SQL = SQL + " DATA_HORA_IMP = SYSDATE" + "," + Chr(13)
    SQL = SQL + " SITUACAO_APOS_IMP = " + MSqlNum(14)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ExportarBR500()
    Dim DataHora As String
    Dim Tb_BdComum_Ctrl As Double
    '****************************************************************************************************************************
    DataHora = "TO_DATE ('" + Format(Date, "DD/MM/YYYY") + " " + CStr(Time) + "','DD/MM/RRRR HH24:MI:SS')"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A035.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A035.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " C.Cartao AS Cartao," + Chr(13)
    SQL = SQL + " 0 AS Tipo," + Chr(13)
    SQL = SQL + " C.Nome AS Nome," + Chr(13)
    SQL = SQL + " C.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " C.Numero AS Numero," + Chr(13)
    SQL = SQL + " C.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " P.Nome AS Cidade," + Chr(13)
    SQL = SQL + " P.UF AS UF," + Chr(13)
    SQL = SQL + " C.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.CgcCpf AS Cpf," + Chr(13)
    SQL = SQL + " C.Rg AS Rg," + Chr(13)
    SQL = SQL + " C.Nascimento AS Nascimento," + Chr(13)
    SQL = SQL + " C.NomeConjuge AS Conjuge," + Chr(13)
    SQL = SQL + " C.CgcCpfConjuge AS CpfConjuge," + Chr(13)
    SQL = SQL + " T.Limite AS Limite," + Chr(13)
    SQL = SQL + " C.Observacao AS Observacao" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadCliente C,CadclienteTipo T,Cep P" + Chr(13)
    SQL = SQL + " WHERE C.Cartao > '0000000'" + Chr(13)
    SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Cep = P.Codigo" + Chr(13)
   'SQL = SQL + " AND   C.Cartao = '0000001'" + Chr(13)   ' PARA TESTE
    SQL = SQL + " ORDER BY C.Cartao"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsCli = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCli.EOF) Then
       TblConsCli.MoveFirst
        While Not (TblConsCli.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "0";                                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
            Print #1, PFormat(TblConsCli("Cartao"), "{##########}");                                                        '002/011 - CARTAO
            Print #1, PFormat(TblConsCli("Tipo"), "#");                                                                     '012/012 - TIPO
            Print #1, MLeftSt(TblConsCli("Nome"), 40);                                                                      '013/052 - NOME
            Print #1, PFormat(TblConsCli("Cpf"), "{###############}");                                                      '053/067 - CPF
            Print #1, Space(20);                                                                                            '068/087 - FILLER
            Print #1, MLeftSt(TblConsCli("Endereco") + " " + TblConsCli("Numero"), 40);                                     '088/127 - ENDERECO
            Print #1, MLeftSt(TblConsCli("Bairro"), 20);                                                                    '128/147 - BAIRRO
            Print #1, MLeftSt(TblConsCli("Cidade"), 20);                                                                    '148/167 - CIDADE
            Print #1, MLeftSt(TblConsCli("Uf"), 2);                                                                         '168/169 - UF
            Print #1, MLeftSt(TblConsCli("Cep"), 8);                                                                        '170/177 - Cep
            Print #1, String(24, "0");                                                                                      '178/201 - FILLER
            Print #1, MLeftSt(TblConsCli("Rg"), 14);                                                                        '202/215 - RG
            '****************************************************************************************************************************
            SQL = " SELECT SUM(Valor) AS UltCompraVr FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND Emissao In (SELECT Max(Emissao) FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + ")"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            UltCompraVr = MVal(TblConDoc("UltCompraVr"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoQtd, SUM(Valor) AS Aberto" + Chr(13)
            SQL = SQL + "   FROM   CobDoc" + Chr(13)
            SQL = SQL + "   WHERE  Cartao = " + MSqlStr(TblConsCli("Cartao")) + Chr(13)
            SQL = SQL + "   AND    PagamentoFlag = '00000000'" + Chr(13)
            SQL = SQL + "   AND    NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoQtd = MVal(TblConDoc("AbertoQtd"))
            Aberto = MVal(TblConDoc("Aberto"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoChQtd, SUM(Valor) AS AbertoCh" + Chr(13)
            SQL = SQL + "   FROM   CobDoc" + Chr(13)
            SQL = SQL + "   WHERE  Cartao = " + MSqlStr(TblConsCli("Cartao")) + Chr(13)
            SQL = SQL + "   AND    PagamentoFlag = '00000000'" + Chr(13)
            SQL = SQL + "   AND    NVL(Liberacao,TO_DATE('01/01/1990','DD/MM/RRRR')) < SYSDATE"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoChQtd = MVal(TblConDoc("AbertoChQtd"))
            AbertoCh = MVal(TblConDoc("AbertoCh"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*) AS AbertoDvQtd FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao")) + " AND  Pagamentoflag = '00000000' AND Especie = " + MSqlStr(UCase("DV"))
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            AbertoDvQtd = MVal(TblConDoc("AbertoDvQtd"))
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            Situacao = "L"
            '****************************************************************************************************************************
            If AbertoDvQtd > 0 Then Situacao = "B"
            '****************************************************************************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " AS Bloqueio" + Chr(13)
            SQL = SQL + " FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE (Cartao  = " + MSqlStr(Trim(TblConsCli("Cartao"))) + Chr(13)
            SQL = SQL + " OR Responsavel =  " + MSqlStr(Trim(TblConsCli("Cartao"))) + ")" + Chr(13)
            SQL = SQL + " AND Especie IN('BV','RB','BQ','DV')" + Chr(13)
            SQL = SQL + " AND  Pagamentoflag = '00000000'"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Bloqueio = MVal(TblCons("Bloqueio"))
            Set TblCons = Nothing
            If Bloqueio > 0 Then
                Situacao = "B"
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            SQL = "SELECT V.BloquearVenda," + Chr(13)
            SQL = SQL + " V.PeriodoAutorizado," + Chr(13)
            SQL = SQL + " D.Vinculo," + Chr(13)
            SQL = SQL + " D.Conceito," + Chr(13)
            SQL = SQL + " D.Tipo AS Tipo" + Chr(13)
            SQL = SQL + " FROM CadDestinatario D,VendaConceito V" + Chr(13)
            SQL = SQL + " WHERE D.Conceito = V.Codigo" + Chr(13)
            SQL = SQL + " AND   Trim(TO_CHAR(REPLACE(REPLACE(REPLACE(D.CnpjCpf,'.',''),'-',''),'/',''),'00000000000000')) = " + MSqlStr(Trim(TblConsCli("Cpf"))) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               Vinculo = PFormat(TblCons("Vinculo"), "{######}")
              ' If MNull(TblCons("BloquearVenda")) = "X" Then
              '     Situacao = "B"
              ' End If
               Dia = Left(TblWorkEmp("Data"), 2)
               Conceito = TblCons("Conceito")
               If Left(TblCons("PeriodoAutorizado"), 2) > Dia Or Right(TblCons("PeriodoAutorizado"), 2) < Dia Then
                  Situacao = "B"
               End If
               Funcionario = "0": If TblCons("Tipo") = "10" Then Funcionario = "1"
            Else
               Vinculo = "000000"
            End If
            Set TblCons = Nothing
            '*********************************************************************************************************************************
            If Situacao = "L" Then
               Print #1, "00";                                                                                              '216/217 - LIBERADO/BLOQUEADO
            Else
               Print #1, "01";
            End If
            '****************************************************************************************************************************
            SQL = " SELECT Max(Emissao) AS UltCompra FROM CobDoc WHERE Cartao = " + MSqlStr(TblConsCli("Cartao"))
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblConDoc("UltCompra")) Then
               UltCompra = "00000000"
            Else
               UltCompra = Format(TblConDoc("UltCompra"), "YYYYMMDD")
            End If
            Set TblConDoc = Nothing
            '****************************************************************************************************************************
            Print #1, UltCompra;                                                                                            '218/225 - ULTIMACOMPRA
            '****************************************************************************************************************************
            Print #1, PFormat(UltCompraVr * 100, "{#############}");                                                        '226/238 - VR.ULTIMACOMPRA
            '****************************************************************************************************************************
            If Not IsNull(TblConsCli("Nascimento")) Then
                Print #1, Format(TblConsCli("Nascimento"), "YYYYMMDD");                                                     '239/246 - NASCIMENTO
            Else
                Print #1, "00000000";
            End If
            Print #1, Funcionario;                                                                                          '247/247 - FUNCIONARIO
            Print #1, PFormat(TblConsCli("Limite") * 100, "{###########}");                                                 '249/258 - VR.LIMITE
            Print #1, PFormat(Aberto * 100, "{###########}");                                                               '259/269 - VR.TOTAL COMPRAS
            '****************************************************************************************************************************
            Print #1, "000000";                                                                                             '270/275 - COD.EMPRESA
            Print #1, "0";                                                                                                  '276/276 - FIDELIZAÇÃO
            Print #1, MLeftSt(TblConsCli("Conjuge"), 40);                                                                   '277/316 - CONJUGE
            Print #1, Space(160);                                                                                           '317/476 - FILLER
            Print #1, PFormat(TblConsCli("CpfConjuge"), "{###############}");                                               '477/491 - CPFCONJUGE
            Print #1, String(60, "0");                                                                                      '492/551 - FILLER
            Print #1, MLeftSt(TblConsCli("Observacao"), 40)                                                                 '552/591 - OBSERVACAO
            '****************************************************************************************************************************
            TblConsCli.MoveNext
        Wend
    End If
    Set TblConsCli = Nothing
    Close
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A040.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A040.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " C.Vinculo AS Vinculo," + Chr(13)
    SQL = SQL + " C.Nome AS Nome," + Chr(13)
    SQL = SQL + " T.Limite AS Limite," + Chr(13)
    SQL = SQL + " DECODE(NVL(V.BloquearVenda,' '),'X','1','0') AS BloquearVenda" + Chr(13)
    SQL = SQL + " FROM  CadDestinatario C,CadClienteTipo T,VendaConceito V" + Chr(13)
    SQL = SQL + " WHERE C.Condicao2 = T.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Conceito = V.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Codigo = C.Vinculo" + Chr(13)
    SQL = SQL + " AND   C.Conceito <> '0'" + Chr(13)
    SQL = SQL + " AND   C.Condicao1 <> '00'" + Chr(13)
    SQL = SQL + " AND   C.Condicao2 <> '00'" + Chr(13)
    SQL = SQL + " AND   C.Ativo = 'X'" + Chr(13)
    SQL = SQL + " AND   C.Tipo IN ('03','10')" + Chr(13)
    SQL = SQL + " ORDER BY C.Vinculo"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsCli = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCli.EOF) Then
       TblConsCli.MoveFirst
        While Not (TblConsCli.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "0";                                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
            Print #1, PFormat(TblConsCli("Vinculo"), "{######}");                                                           '002/007 - VINCULO
            Print #1, MLeftSt(TblConsCli("Nome"), 40);                                                                      '008/047 - NOME
            Print #1, PFormat(TblConsCli("Limite") * 100, "{###########}");                                                 '048/058 - LIMITE
            '********************************************************************************************************************
            SQL = " SELECT NVL(SUM(Valor),0) AS Saldo FROM CartDocumento WHERE Devedor " + Vinculo_Codigo(TblConsCli("Vinculo"), "CadDestinatario") + " AND Pagamento IS NULL"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            Saldo = MVal(TblConDoc("Saldo"))
            Set TblConDoc = Nothing
            '********************************************************************************************************************
            Print #1, PFormat(Saldo * 100, "{###########}");                                                                '059/069 - SALDO
            Print #1, TblConsCli("BloquearVenda");                                                                          '070/070 - BLOQUEAR VENDA
            Print #1, String(81, "0");                                                                                      '071/151 - FILLER
            Print #1, String(1, " ");                                                                                       '152/152 - FILLER
            Print #1, String(43, "0");                                                                                      '153/195 - FILLER
            Print #1, String(1, " ");                                                                                       '196/196 - FILLER
            Print #1, String(1, "0")                                                                                        '197/197 - FILLER
            '********************************************************************************************************************
            TblConsCli.MoveNext
        Wend
    End If
    Set TblConsCli = Nothing
    Close
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A055.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A055.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " C.Vinculo AS Vinculo," + Chr(13)
    SQL = SQL + " C.Nome AS Nome," + Chr(13)
    SQL = SQL + " C.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " C.Numero AS Numero," + Chr(13)
    SQL = SQL + " T.Limite AS Limite," + Chr(13)
    SQL = SQL + " DECODE(NVL(V.BloquearVenda,' '),'X','1','0') AS BloquearVenda" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadDestinatario C,CadClienteTipo T,VendaConceito V,CadDestinatario CV" + Chr(13)
    SQL = SQL + " WHERE C.Condicao2 = T.Codigo" + Chr(13)
    SQL = SQL + " AND   CV.Conceito = V.Codigo" + Chr(13)
    SQL = SQL + " AND   CV.Codigo = C.Vinculo" + Chr(13)
    SQL = SQL + " AND   CV.Conceito <> '0'" + Chr(13)
    SQL = SQL + " AND   CV.Condicao1 <> '00'" + Chr(13)
    SQL = SQL + " AND   CV.Condicao2 <> '00'" + Chr(13)
    SQL = SQL + " AND   CV.Ativo = 'X'" + Chr(13)
    SQL = SQL + " AND   CV.Tipo IN ('03','10')" + Chr(13)
    SQL = SQL + " AND   C.Conceito <> '0'" + Chr(13)
    SQL = SQL + " AND   C.Condicao1 <> '00'" + Chr(13)
    SQL = SQL + " AND   C.Condicao2 <> '00'" + Chr(13)
    SQL = SQL + " AND   C.Ativo = 'X'" + Chr(13)
    SQL = SQL + " AND   C.Tipo IN ('03','10')" + Chr(13)
    SQL = SQL + " ORDER BY C.Codigo"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsCli = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCli.EOF) Then
       TblConsCli.MoveFirst
        While Not (TblConsCli.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "0";                                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
            Print #1, PFormat(TblConsCli("Vinculo"), "{######}");                                                           '002/007 - VINCULO
            Print #1, MLeftSt(PFormat(TblConsCli("Codigo"), "{######}"), 16);                                               '008/023 - CARTAO
            Print #1, MLeftSt(TblConsCli("Nome"), 40);                                                                      '024/063 - NOME
            Print #1, PFormat(TblConsCli("Limite") * 100, "{###########}");                                                 '064/074 - LIMITE
            '********************************************************************************************************************
            SQL = " SELECT SUM(Valor) AS Saldo FROM CartDocumento WHERE Devedor = " + MSqlStr(TblConsCli("Codigo")) + " AND Pagamento IS NULL"
            Set TblConDoc = AbreTabela.SqlSELECT(SQL)
            Saldo = MVal(TblConDoc("Saldo"))
            Set TblConDoc = Nothing
            '********************************************************************************************************************
            Print #1, PFormat(Saldo * 100, "{###########}");                                                                '075/085 - SALDO
            Print #1, TblConsCli("BloquearVenda");                                                                          '086/086 - BLOQUEARVENDA
            Print #1, String(4, "0");                                                                                       '087/090 - FILLER
            Print #1, String(6, " ");                                                                                       '091/096 - FILLER
            Print #1, MLeftSt(TblConsCli("Endereco") + " " + TblConsCli("Numero"), 40)                                      '097/136 - ENDERECO
            '********************************************************************************************************************
            TblConsCli.MoveNext
        Wend
    End If
    Set TblConsCli = Nothing
    Close
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    SairOk = True
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

