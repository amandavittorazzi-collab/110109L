VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmCartCobrancaTx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exportação de Devedores e Documentos para o Cobrança"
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
   Icon            =   "FrmCartCobrancaTx.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5640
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VBUProgressBarControl.VBUProgress Termometro1 
         Height          =   315
         Left            =   210
         Top             =   4710
         Width           =   8000
         _ExtentX        =   14102
         _ExtentY        =   556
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
         Picture         =   "FrmCartCobrancaTx.frx":030A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   800
         Left            =   210
         Picture         =   "FrmCartCobrancaTx.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5500
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   800
         Left            =   6240
         Picture         =   "FrmCartCobrancaTx.frx":0BF0
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   5500
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4365
         Left            =   180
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
         Begin VB.TextBox TxtVencido 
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
            Left            =   6720
            TabIndex        =   13
            Text            =   "5"
            Top             =   3660
            Visible         =   0   'False
            Width           =   435
         End
         Begin VB.CheckBox ChkVencido 
            Caption         =   "BLOQUEAR CLIENTES COM  ATRASOS DE PAGAMENTOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   555
            Left            =   4800
            TabIndex        =   11
            Top             =   3150
            Width           =   3105
         End
         Begin VB.CheckBox ChkFuncionarios 
            Caption         =   "BLOQUEAR VENDAS A FUNCIONARIOS (TIPO 10)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   555
            Left            =   4800
            TabIndex        =   10
            Top             =   2670
            Visible         =   0   'False
            Width           =   2565
         End
         Begin VB.CheckBox ChkBloq 
            Caption         =   "BLOQUEAR E NÃO LIBERAR  NOVAS COMPRAS MESMO COM SENHA DO FISCAL E/OU GERENTE QUANDO O LIMITE ESTOURADO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   765
            Left            =   4800
            TabIndex        =   9
            Top             =   1890
            Value           =   1  'Checked
            Width           =   3105
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   210
            Left            =   1440
            TabIndex        =   8
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   1740
            Width           =   160
         End
         Begin VB.ListBox ListaTipo 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2205
            Left            =   1380
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   6
            Top             =   1980
            Width           =   3045
         End
         Begin VB.Label LblVencido 
            AutoSize        =   -1  'True
            Caption         =   "&Vencidos a mais de :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   225
            Index           =   0
            Left            =   4800
            TabIndex        =   12
            Top             =   3705
            Visible         =   0   'False
            Width           =   1785
         End
         Begin VB.Label LblVencido 
            AutoSize        =   -1  'True
            Caption         =   "Dias"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   225
            Index           =   1
            Left            =   7290
            TabIndex        =   14
            Top             =   3705
            Visible         =   0   'False
            Width           =   390
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "            Atenção !!!           Não serão exportados os destinatários com conceito    0 - A DEFINIR"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1095
            Left            =   5250
            TabIndex        =   7
            Top             =   780
            Width           =   2565
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3960
            Left            =   8160
            Picture         =   "FrmCartCobrancaTx.frx":14BA
            Stretch         =   -1  'True
            Top             =   240
            Width           =   2400
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   " TIPO DE DEVEDOR"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   240
            Left            =   1380
            TabIndex        =   3
            Top             =   1710
            Width           =   3045
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Exportação de Devedores e Documentos para o Cobrança"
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
            Height          =   1920
            Left            =   210
            TabIndex        =   2
            Top             =   150
            Width           =   5370
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro2 
         Height          =   315
         Left            =   210
         Top             =   5070
         Width           =   8000
         _ExtentX        =   14102
         _ExtentY        =   556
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
         Picture         =   "FrmCartCobrancaTx.frx":6D91
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblTermometro2 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   8310
         TabIndex        =   16
         Top             =   5070
         Width           =   2900
      End
      Begin VB.Label LblTermometro1 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8310
         TabIndex        =   15
         Top             =   4710
         Width           =   2900
      End
   End
End
Attribute VB_Name = "FrmCartCobrancaTx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    Termometro1.Visible = False
    Termometro2.Visible = False
    LblTermometro1.Visible = False
    LblTermometro2.Visible = False
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    ListaTipo.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM  " + TabelaDestinatarioTipo + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT Tipo FROM  " + TabelaDestinatario + " GROUP BY Tipo)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
      If Not (TblCons.EOF) Then
          TblCons.MoveFirst
          While Not (TblCons.EOF)
              ListaTipo.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
              TblCons.MoveNext
          Wend
      End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub ChkVencido_Click()
    If ChkVencido.Value = 0 Then
        LblVencido(0).Visible = False
        LblVencido(1).Visible = False
        TxtVencido.Visible = False
    Else
        LblVencido(0).Visible = True
        LblVencido(1).Visible = True
        TxtVencido.Visible = True
        TxtVencido.SetFocus
    End If
End Sub
Private Sub TxtVencido_GotFocus()
    TxtVencido.SelStart = 0
    TxtVencido.SelLength = Len(TxtVencido)
    TxtVencido.BackColor = &H80000016
End Sub
Private Sub TxtVencido_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencido_LostFocus()
    TxtVencido.BackColor = &H80000005
    If Len(TxtVencido) <> 0 Then
        MascTip = "999#": MascCpo = TxtVencido: Mascara: TxtVencido = MascRet
    End If
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaTipo.ListCount - 1
            ListaTipo.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaTipo.ListCount - 1
            ListaTipo.Selected(A) = True
        Next A
    End If
    ListaTipo.TopIndex = 0
    ListaTipo.ListIndex = -1
End Sub
Private Sub CmdImpOK_Click()
    If PLstCount(ListaTipo) = 0 Then
        MsgBox "Selecione pelo menos um Tipo ...", vbInformation, "Atenção !!!"
        Exit Sub
    End If
    Exportar
End Sub
Private Sub Exportar()
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Dim VrDevedor As Double
    Dim VrLimite As Double
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Arq = "C:\Linner\Video"
    Open Arq For Output As #1
    Print #1, "DEVEDORES NÃO INCLUIDOS NO SISTEMA .... "
    Print #1,
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadClienteDevTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CadClienteDevTmp" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT Codigo, CnpjCpf,IeRg  " + Chr(13)
    SQL = SQL + " FROM  CadDestinatario" + Chr(13)
    SQL = SQL + " WHERE TRIM(CnpjCpf) IS NOT NULL"
    SQL = SQL + " AND   Conceito <> " + MSqlStr("0") + Chr(13)
    SQL = SQL + PLstSel("A", ListaTipo, 2, "L", True, "Tipo") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + UsuarioOracle + ".CadClienteDevTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CnpjCpf ON " + UsuarioOracle + ".CadClienteDevTmp (CnpjCpf) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CobDoc WHERE Especie = " + MSqlStr("CV")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM  " + UsuarioOracle + ".CadClienteDevTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        Termometro1.Max = MNull(TblCons(0)) + 1
        Termometro1.Min = 0
        Termometro1.Value = 0
        Termometro1.Visible = True
        LblTermometro1.Visible = True
        DoEvents
        Set TblCons = Nothing
        '************************************************************************************************************************
        Okk = True
        OkkGeral = False
        '************************************************************************************************************************
        SQL = "SELECT * FROM  " + UsuarioOracle + ".CadClienteDevTmp"
        Set TblConsDev = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsDev.EOF) Then
            TblConsDev.MoveFirst
            While Not (TblConsDev.EOF)
                '****************************************************************************************************************
                Termometro1.Value = Termometro1.Value + 1: LblTermometro1.Caption = "DESTINATÁRIO : " + TblConsDev("Codigo"): DoEvents
                DoEvents
                '****************************************************************************************************************
                SQL = "SELECT ROWID,Nome,Empresa,Cep,Endereco,Numero,Bairro,Fone1,Condicao2,Cadastro,Ativo FROM  CadDestinatario WHERE Codigo = " + MSqlStr(TblConsDev("Codigo"))
                Set TblConsDes = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                CodigoDes = TblConsDev("Codigo")
                EmpresaBase = TblConsDes("Empresa")
                CnpjCpfDes = MFormat(MLimpaCpo(TblConsDev("CnpjCpf"), 20, True), "{##############}")
                IeRgDes = Trim(PFormat(MLimpaCpo(MNull(TblConsDev("IeRg")), 20, True), "99999999999999"))
                If CnpjCpfDes <> "00000000000000" Then
                    CartaoDes = EmpresaBase + Mid(TblConsDev("Codigo"), 1, 5)
                    CartaoCli = "0000000"
                    CnpjCpfCli = "00000000000000"
                    CartaoTipo = "00"
                    CartaoOk = False
                    '************************************************************************************************************
                    If CartaoOk = False Then
                        SQL = "SELECT Cartao,CgcCpf,Tipo FROM  CadCliente WHERE Cartao = " + MSqlStr(CartaoDes)
                        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsCli.EOF) Then CartaoOk = True: CartaoCli = TblConsCli("Cartao"): CnpjCpfCli = TblConsCli("CgcCpf"): CartaoTipo = TblConsCli("Tipo")
                        Set TblConsCli = Nothing
                    End If
                    '************************************************************************************************************
                    If CartaoOk = False Then
                        SQL = "SELECT Cartao,CgcCpf,Tipo FROM  CadCliente WHERE CgcCpf = " + MSqlStr(CnpjCpfDes)
                        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsCli.EOF) Then CartaoOk = True: CartaoCli = TblConsCli("Cartao"): CnpjCpfCli = TblConsCli("CgcCpf"): CartaoTipo = TblConsCli("Tipo")
                        Set TblConsCli = Nothing
                    End If
                    '************************************************************************************************************
                    If CartaoOk = False Then
                        CartaoDes = PSqlRegSeq("CadCliente")
                        SQL = "UPDATE CadDestinatario SET " + Chr(13)
                        SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoDes)
                        SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsDes("ROWID"))
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = "INSERT INTO CadCliente(" + Chr(13)
                        SQL = SQL + "Cartao , " + Chr(13)
                        SQL = SQL + "CgcCpf , " + Chr(13)
                        SQL = SQL + "Rg , " + Chr(13)
                        SQL = SQL + "Cep , " + Chr(13)
                        SQL = SQL + "Nome , " + Chr(13)
                        SQL = SQL + "Endereco , " + Chr(13)
                        SQL = SQL + "Numero , " + Chr(13)
                        SQL = SQL + "Bairro, " + Chr(13)
                        SQL = SQL + "Fone , " + Chr(13)
                        SQL = SQL + "Loja , " + Chr(13)
                        SQL = SQL + "CartaoAtivo , " + Chr(13)
                        SQL = SQL + "Tipo , " + Chr(13)
                        SQL = SQL + "Observacao , " + Chr(13)
                        SQL = SQL + "Inclusao, " + Chr(13)
                        SQL = SQL + "UltimaAlteracao) " + Chr(13)
                        SQL = SQL + "VALUES( " + Chr(13)
                        SQL = SQL + AspTip + CartaoDes + AspTip + " ," + Chr(13)
                        SQL = SQL + MSqlStr(CnpjCpfDes) + " ," + Chr(13)
                        SQL = SQL + MSqlStr(IeRgDes) + " ," + Chr(13)
                        SQL = SQL + AspTip + TblConsDes("Cep") + AspTip + " ," + Chr(13)
                        SQL = SQL + AspTip + TblConsDes("Nome") + AspTip + " ," + Chr(13)
                        SQL = SQL + AspTip + MNull(TblConsDes("Endereco")) + AspTip + " ," + Chr(13)
                        SQL = SQL + AspTip + MNull(TblConsDes("Numero")) + AspTip + " ," + Chr(13)
                        SQL = SQL + AspTip + MNull(TblConsDes("Bairro")) + AspTip + " ," + Chr(13)
                        SQL = SQL + AspTip + MNull(TblConsDes("Fone1")) + AspTip + " ," + Chr(13)
                        SQL = SQL + MSqlStr(MFormat(TblConsDes("Empresa"), "##")) + " ," + Chr(13)
                        SQL = SQL + AspTip + MNull(TblConsDes("Ativo")) + AspTip + " ," + Chr(13)
                        SQL = SQL + MSqlStr(MFormat(TblConsDes("Condicao2"), "##")) + " ," + Chr(13)
                        SQL = SQL + AspTip + "CLIENTE INCLUIDO PELO SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes + AspTip + " ," + Chr(13)
                        SQL = SQL + MSqlDat(TblConsDes("Cadastro")) + " ," + Chr(13)
                        SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )"
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        CartaoOk = True
                        CnpjCpfCli = CnpjCpfDes
                        CartaoCli = CartaoDes
                        CartaoTipo = TblConsDes("Condicao2")
                        '********************************************************************************************************
                    End If
                    If CartaoOk = True And CnpjCpfDes = CnpjCpfCli Then
                        SQL = "UPDATE CadDestinatario SET " + Chr(13)
                        SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoCli) + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = "UPDATE CadCliente SET " + Chr(13)
                        SQL = SQL + " Nome = " + AspTip + TblConsDes("Nome") + AspTip + " ," + Chr(13)
                       ' MANTER COMO ESTA NO COBRANÇA
                       'SQL = SQL + " CartaoAtivo = " + MSqlStr("X") + " ," + Chr(13)
                        If IeRgDes <> "" Then
                            SQL = SQL + " Rg = " + MSqlStr(IeRgDes) + " ," + Chr(13)
                        End If
                        SQL = SQL + " Loja = " + MSqlStr(MFormat(TblConsDes("Empresa"), "##")) + " ," + Chr(13)
                        SQL = SQL + " Tipo = " + MSqlStr(MFormat(TblConsDes("Condicao2"), "##")) + " ," + Chr(13)
                        SQL = SQL + " Endereco = " + AspTip + MNull(TblConsDes("Endereco")) + AspTip + " ," + Chr(13)
                        SQL = SQL + " Numero = " + AspTip + MNull(TblConsDes("Numero")) + AspTip + " ," + Chr(13)
                        SQL = SQL + " Bairro = " + AspTip + MNull(TblConsDes("Bairro")) + AspTip + " ," + Chr(13)
                        SQL = SQL + " Fone = " + AspTip + MNull(TblConsDes("Fone1")) + AspTip + " ," + Chr(13)
                        SQL = SQL + " Observacao = " + AspTip + "SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes + AspTip + " " + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Cartao = " + MSqlStr(CartaoCli)
                        AbreTabela.SqlSELECT (SQL)
                        Okk = True
                    Else
                        '********************************************************************************************************
                        SQL = "SELECT Cartao FROM  CadCliente WHERE CgcCpf = " + MSqlStr(CnpjCpfDes)
                        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsCli.EOF) Then
                                '********************************************************************************************************
                                CartaoOk = True
                                CnpjCpfCli = CnpjCpfDes
                                CartaoCli = TblConsCli("Cartao")
                                CartaoDes = CartaoCli
                                '********************************************************************************************************
                                SQL = "UPDATE CadDestinatario SET " + Chr(13)
                                SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoCli) + Chr(13)
                                SQL = SQL + " WHERE " + Chr(13)
                                SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
                                AbreTabela.SqlSELECT (SQL)
                                '********************************************************************************************************
                        Else
                                Print #1, CnpjCpfDes + " " + CodigoDes + " DEVERIA SER : " + CartaoCli;
                                CartaoDes = PSqlRegSeq("CadCliente")
                                CartaoCli = CartaoDes
                                '********************************************************************************************************
                                Print #1, " INCLUIDO COM O CODIGO : " + CartaoDes
                                '********************************************************************************************************
                                SQL = "UPDATE CadDestinatario SET " + Chr(13)
                                SQL = SQL + " Observacao = " + MSqlStr("SISTEMA COBRANÇA - CARTÃO NUM :" + CartaoDes)
                                SQL = SQL + " WHERE " + Chr(13)
                                SQL = SQL + " ROWID = " + MSqlStr(TblConsDes("ROWID"))
                                AbreTabela.SqlSELECT (SQL)
                                '********************************************************************************************************
                                SQL = "INSERT INTO CadCliente(" + Chr(13)
                                SQL = SQL + "Cartao , " + Chr(13)
                                SQL = SQL + "CgcCpf , " + Chr(13)
                                SQL = SQL + "Rg , " + Chr(13)
                                SQL = SQL + "Cep , " + Chr(13)
                                SQL = SQL + "Nome , " + Chr(13)
                                SQL = SQL + "Endereco , " + Chr(13)
                                SQL = SQL + "Numero , " + Chr(13)
                                SQL = SQL + "Bairro, " + Chr(13)
                                SQL = SQL + "Fone , " + Chr(13)
                                SQL = SQL + "Loja , " + Chr(13)
                                SQL = SQL + "CartaoAtivo , " + Chr(13)
                                SQL = SQL + "Tipo , " + Chr(13)
                                SQL = SQL + "Observacao , " + Chr(13)
                                SQL = SQL + "Inclusao, " + Chr(13)
                                SQL = SQL + "UltimaAlteracao) " + Chr(13)
                                SQL = SQL + "VALUES( " + Chr(13)
                                SQL = SQL + AspTip + CartaoDes + AspTip + " ," + Chr(13)
                                SQL = SQL + MSqlStr(CnpjCpfDes) + " ," + Chr(13)
                                SQL = SQL + MSqlStr(IeRgDes) + " ," + Chr(13)
                                SQL = SQL + AspTip + TblConsDes("Cep") + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + TblConsDes("Nome") + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + MNull(TblConsDes("Endereco")) + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + MNull(TblConsDes("Numero")) + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + MNull(TblConsDes("Bairro")) + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + MNull(TblConsDes("Fone1")) + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + TblConsDes("Empresa") + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + MNull(TblConsDes("Ativo")) + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + TblConsDes("Condicao2") + AspTip + " ," + Chr(13)
                                SQL = SQL + AspTip + "CLIENTE INCLUIDO PELO SISTEMA DE CARTEIRA - CODIGO : " + CodigoDes + AspTip + " ," + Chr(13)
                                SQL = SQL + MSqlDat(TblConsDes("Cadastro")) + " ," + Chr(13)
                                SQL = SQL + MSqlDat(Format(Date, "DD/MM/YYYY")) + " )"
                                AbreTabela.SqlSELECT (SQL)
                                '********************************************************************************************************
                                CartaoOk = True
                                CnpjCpfCli = CnpjCpfDes
                                CartaoCli = CartaoDes
                                '********************************************************************************************************
                                OkGeral = True
                            End If
                            Set TblConsCli = Nothing
                    End If
                    '********************************************************************************************************************
                    If Okk = True Then
                        '****************************************************************************************************************
                        ' EXCLUINDO DOCUMENTO BLOQUEIO
                        '****************************************************************************************************************
                        SQL = "DELETE CobDocCobr WHERE Registro IN (SELECT Registro FROM CobDoc WHERE Cartao = " + MSqlStr(CartaoCli) + " AND Especie IN ('BQ','BV'))"
                        AbreTabela.SqlSELECT (SQL)
                        '****************************************************************************************************************
                        SQL = "DELETE CobDoc WHERE Cartao = " + MSqlStr(CartaoCli) + " AND Especie IN ('BQ','BV')"
                        AbreTabela.SqlSELECT (SQL)
                        '****************************************************************************************************************
                        SQL = "SELECT COUNT(*),SUM(Valor) FROM CartDocumento WHERE Devedor = " + MSqlStr(CodigoDes)
                        SQL = SQL + " AND Pagamento IS NULL"
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If TblCons(0) > 0 Then
                            Termometro2.Min = 0
                            Termometro2.Value = 0
                            Termometro2.Max = MNull(TblCons(0)) + 1
                            Termometro2.Visible = True
                            LblTermometro2.Visible = True
                            VrDevedor = MNull(TblCons(1))
                            Set TblCons = Nothing
                            '****************************************************************************************************
                            SQL = "SELECT * FROM CartDocumento WHERE Devedor = " + MSqlStr(CodigoDes)
                            SQL = SQL + " AND Pagamento IS NULL"
                            Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsDoc.EOF) Then
                                TblConsDoc.MoveFirst
                                While Not (TblConsDoc.EOF)
                                    Termometro2.Value = Termometro2.Value + 1: LblTermometro2.Caption = "DOC.REG. : " + Registro: DoEvents
                                    '****************************************************************************************************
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
                                    '****************************************************************************************************
                                    Registro = PSqlRegSeq("CobDoc")
                                    '****************************************************************************************************
                                    SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                                      'REGISTRO
                                    SQL = SQL + MSqlDat(TblConsDoc("Emissao")) + ", " + Chr(13)                         'ENTRADA
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'LOTE
                                    SQL = SQL + MSqlStr(EmpresaBase) + ", " + Chr(13)                                   'LOJA
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'CHECKOUT
                                    SQL = SQL + MSqlStr(Replace(TblConsDoc("Documento"), "-", "")) + ", " + Chr(13)     'DOCUMENTO
                                    SQL = SQL + MSqlStr("CV") + ", " + Chr(13)                                          'ESPECIE
                                    SQL = SQL + MSqlStr("000") + ", " + Chr(13)                                         'BANCO
                                    SQL = SQL + MSqlStr("0000000") + ", " + Chr(13)                                     'AGENCIA
                                    SQL = SQL + MSqlStr("000000000") + ", " + Chr(13)                                   'CONTA
                                    SQL = SQL + MSqlStr(Left(TblConsDes("Nome"), 30)) + ", " + Chr(13)                  'NOME
                                                                                                                        'OBSERVACAO
                                    SQL = SQL + MSqlStr(Left("INCLUIDO DO CARTEIRA EM " + Format(Date, "DD/MM/YYYY"), 30)) + ", " + Chr(13)
                                    SQL = SQL + MSqlDat(TblConsDoc("Emissao")) + ", " + Chr(13)                         'EMISSAO
                                    SQL = SQL + MSqlDat(TblConsDoc("Vencimento")) + ", " + Chr(13)                      'VENCIMENTO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'PAGAMENTO
                                    SQL = SQL + MSqlNum(TblConsDoc("Valor")) + ", " + Chr(13)                           'VALOR
                                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                          'COBRADOR
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'ALINEA
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'TRANSMITIDO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'EFETIVADO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'FINANCEIRO
                                    MascTip = "##/##/####": MascCpo = Format(Date, "DDMMYY"): Mascara
                                    SQL = SQL + MascRetSql + ", " + Chr(13)                                             'ALTERADO
                                    SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                    'CNPJCPFCHEQUE
                                    SQL = SQL + MSqlStr(CartaoCli) + " ," + Chr(13)                                     'CARTAO
                                    SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                    'CNPJCPFRESPONSAVEL
                                    SQL = SQL + MSqlStr(CartaoCli) + ") " + Chr(13)                                     'CARTAORESPONSAVEL
                                    AbreTabela.SqlSELECT (SQL)
                                    TblConsDoc.MoveNext
                                Wend
                            End If
                            Set TblConsDoc = Nothing
                            If VrDevedor > 0 And ChkBloq.Value = 1 Then
                                '****************************************************************************************************************
                                ' INCLUINDO DOCUMENTO BLOQUEIO
                                '****************************************************************************************************************
                                SQL = " SELECT D.Tipo AS Tipo," + Chr(13)
                                SQL = SQL + " D.Credito AS Credito," + Chr(13)
                                SQL = SQL + " T.Limite AS Limite" + Chr(13)
                                SQL = SQL + " FROM  CadDestinatario D,CadClienteTipo T" + Chr(13)
                                SQL = SQL + " WHERE D.Condicao2 = T.Codigo" + Chr(13)
                                SQL = SQL + " AND   D.Codigo = " + MSqlStr(CodigoDes)
                                Set TblConsLim = AbreTabela.SqlSELECT(SQL)
                                VrLimite = TblConsLim("Limite")
                                Tipo = TblConsLim("Tipo")
                                Set TblConsLim = Nothing
                                '****************************************************************************************************************
                                If VrDevedor >= VrLimite Then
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
                                    '****************************************************************************************************
                                    Registro = PSqlRegSeq("CobDoc")
                                    '****************************************************************************************************
                                    SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                                      'REGISTRO
                                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'ENTRADA
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'LOTE
                                    SQL = SQL + MSqlStr(EmpresaBase) + ", " + Chr(13)                                   'LOJA
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'CHECKOUT
                                    SQL = SQL + MSqlStr("00000000") + ", " + Chr(13)                                    'DOCUMENTO
                                    SQL = SQL + MSqlStr("BQ") + ", " + Chr(13)                                          'ESPECIE
                                    SQL = SQL + MSqlStr("000") + ", " + Chr(13)                                         'BANCO
                                    SQL = SQL + MSqlStr("0000000") + ", " + Chr(13)                                     'AGENCIA
                                    SQL = SQL + MSqlStr("000000000") + ", " + Chr(13)                                   'CONTA
                                    SQL = SQL + MSqlStr(Left(TblConsDes("Nome"), 30)) + ", " + Chr(13)                  'NOME
                                                                                                                        'OBSERVACAO
                                    SQL = SQL + MSqlStr(Left("BLOQUEADO CARTEIRA EM " + Format(Date, "DD/MM/YY"), 30)) + ", " + Chr(13)
                                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'EMISSAO
                                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'VENCIMENTO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'PAGAMENTO
                                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                             'VALOR
                                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                          'COBRADOR
                                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'ALINEA
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'TRANSMITIDO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'EFETIVADO
                                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'FINANCEIRO
                                    MascTip = "##/##/####": MascCpo = Format(Date, "DDMMYY"): Mascara
                                    SQL = SQL + MascRetSql + ", " + Chr(13)                                             'ALTERADO
                                    SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                    'CNPJCPFCHEQUE
                                    SQL = SQL + MSqlStr(CartaoCli) + " ," + Chr(13)                                     'CARTAO
                                    SQL = SQL + MSqlStr(CnpjCpfDes) + ", " + Chr(13)                                    'CNPJCPFRESPONSAVEL
                                    SQL = SQL + MSqlStr(CartaoCli) + ") " + Chr(13)                                     'CARTAORESPONSAVEL
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                                '****************************************************************************************************************
                            End If
                        End If
                    End If
                End If
                Termometro2.Value = Termometro2.Max
                TblConsDev.MoveNext
            Wend
        End If
        Set TblConsDev = Nothing
    End If
    
    '****************************************************************************************************************
    ' BLOQUEIO DE FUNCIONARIOS
    '****************************************************************************************************************
    If ChkFuncionarios.Value = 1 Then
        SQL = " SELECT C.Cartao AS Cartao,C.Nome AS Nome,C.CgcCpf AS CnpjCpf " + Chr(13)
        SQL = SQL + " FROM CadDestinatario D,CadCliente C" + Chr(13)
        SQL = SQL + " WHERE D.Tipo = '10'" + Chr(13)
        SQL = SQL + " AND TRIM(TO_CHAR(REPLACE(Replace(REPLACE(D.CnpjCpf,'.',''),'/',''),'-'),'00000000000000')) = C.CgcCpf" + Chr(13)
        Set TblConsFun = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsFun.EOF) Then
           TblConsFun.MoveFirst
           While Not (TblConsFun.EOF)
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
                '****************************************************************************************************
                Registro = PSqlRegSeq("CobDoc")
                '****************************************************************************************************
                SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                                      'REGISTRO
                SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'ENTRADA
                SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'LOTE
                SQL = SQL + MSqlStr(EmpresaBase) + ", " + Chr(13)                                   'LOJA
                SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'CHECKOUT
                SQL = SQL + MSqlStr("00000000") + ", " + Chr(13)                                    'DOCUMENTO
                SQL = SQL + MSqlStr("BQ") + ", " + Chr(13)                                          'ESPECIE
                SQL = SQL + MSqlStr("000") + ", " + Chr(13)                                         'BANCO
                SQL = SQL + MSqlStr("0000000") + ", " + Chr(13)                                     'AGENCIA
                SQL = SQL + MSqlStr("000000000") + ", " + Chr(13)                                   'CONTA
                SQL = SQL + MSqlStr(Left(TblConsFun("Nome"), 30)) + ", " + Chr(13)                  'NOME
                                                                                                    'OBSERVACAO
                SQL = SQL + MSqlStr(Left("BLOQUEADO CARTEIRA EM " + Format(Date, "DD/MM/YY"), 30)) + ", " + Chr(13)
                SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'EMISSAO
                SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'VENCIMENTO
                SQL = SQL + "Null" + ", " + Chr(13)                                                 'PAGAMENTO
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                             'VALOR
                SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                          'COBRADOR
                SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'ALINEA
                SQL = SQL + "Null" + ", " + Chr(13)                                                 'TRANSMITIDO
                SQL = SQL + "Null" + ", " + Chr(13)                                                 'EFETIVADO
                SQL = SQL + "Null" + ", " + Chr(13)                                                 'FINANCEIRO
                MascTip = "##/##/####": MascCpo = Format(Date, "DDMMYY"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                             'ALTERADO
                SQL = SQL + MSqlStr(TblConsFun("CnpjCpf")) + ", " + Chr(13)                         'CNPJCPFCHEQUE
                SQL = SQL + MSqlStr(TblConsFun("Cartao")) + " ," + Chr(13)                          'CARTAO
                SQL = SQL + MSqlStr(TblConsFun("CnpjCpf")) + ", " + Chr(13)                         'CNPJCPFRESPONSAVEL
                SQL = SQL + MSqlStr(TblConsFun("Cartao")) + ") " + Chr(13)                          'CARTAORESPONSAVEL
                AbreTabela.SqlSELECT (SQL)
                TblConsFun.MoveNext
           Wend
        End If
    End If
    
    '****************************************************************************************************************
    ' BLOQUEIO POR ATRASO
    '****************************************************************************************************************
    If ChkVencido.Value = 1 Then
        '************************************************************************************************************
        SQL = " SELECT C.CnpjCpf , MAX(TRUNC(SYSDATE) - D.Vencimento) AS Dias " + Chr(13)
        SQL = SQL + " FROM CartDocumento D,CadDestinatario C" + Chr(13)
        SQL = SQL + " WHERE D.Devedor = C.Codigo" + Chr(13)
        SQL = SQL + " AND   Pagamento IS NULL" + Chr(13)
        SQL = SQL + " AND   TRUNC(SYSDATE) - D.Vencimento >  " + TxtVencido + Chr(13)
        SQL = SQL + " GROUP BY C.CnpjCpf"
        Set TblConsAtraso = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsAtraso.EOF) Then
           TblConsAtraso.MoveFirst
           While Not (TblConsAtraso.EOF)
                '*****************************************************************************************************
                SQL = " SELECT CgcCpf,Cartao,Nome " + Chr(13)
                SQL = SQL + " FROM CadCliente" + Chr(13)
                SQL = SQL + " WHERE CgcCpf = " + MSqlStr(MFormat(TblConsAtraso("CnpjCpf"), "{##############}"))
                Set TblConsAtrasoCli = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsAtrasoCli.EOF) Then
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
                    '****************************************************************************************************
                    Registro = PSqlRegSeq("CobDoc")
                    '****************************************************************************************************
                    SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                                      'REGISTRO
                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'ENTRADA
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'LOTE
                    SQL = SQL + MSqlStr(EmpresaBase) + ", " + Chr(13)                                   'LOJA
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'CHECKOUT
                    SQL = SQL + MSqlStr("00000000") + ", " + Chr(13)                                    'DOCUMENTO
                    SQL = SQL + MSqlStr("BV") + ", " + Chr(13)                                          'ESPECIE
                    SQL = SQL + MSqlStr("000") + ", " + Chr(13)                                         'BANCO
                    SQL = SQL + MSqlStr("0000000") + ", " + Chr(13)                                     'AGENCIA
                    SQL = SQL + MSqlStr("000000000") + ", " + Chr(13)                                   'CONTA
                    SQL = SQL + MSqlStr(Left(TblConsAtrasoCli("Nome"), 30)) + ", " + Chr(13)            'NOME
                                                                                                        'OBSERVACAO
                    SQL = SQL + MSqlStr(Left("BLOQ.CARTEIRA ATRASO DE " + Trim(TblConsAtraso("Dias")) + " DD", 30)) + ", " + Chr(13)
                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'EMISSAO
                    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)                            'VENCIMENTO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'PAGAMENTO
                    SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                             'VALOR
                    SQL = SQL + MSqlStr("99") + ", " + Chr(13)                                          'COBRADOR
                    SQL = SQL + MSqlStr("00") + ", " + Chr(13)                                          'ALINEA
                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'TRANSMITIDO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'EFETIVADO
                    SQL = SQL + "Null" + ", " + Chr(13)                                                 'FINANCEIRO
                    MascTip = "##/##/####": MascCpo = Format(Date, "DDMMYY"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                             'ALTERADO
                    SQL = SQL + MSqlStr(TblConsAtrasoCli("CgcCpf")) + ", " + Chr(13)                    'CNPJCPFCHEQUE
                    SQL = SQL + MSqlStr(TblConsAtrasoCli("Cartao")) + " ," + Chr(13)                    'CARTAO
                    SQL = SQL + MSqlStr(TblConsAtrasoCli("CgcCpf")) + ", " + Chr(13)                    'CNPJCPFRESPONSAVEL
                    SQL = SQL + MSqlStr(TblConsAtrasoCli("Cartao")) + ") " + Chr(13)                    'CARTAORESPONSAVEL
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsAtrasoCli = Nothing
                TblConsAtraso.MoveNext
           Wend
        End If
    End If

    '****************************************************************************************************************
    Termometro1.Value = Termometro1.Max
    Screen.MousePointer = 0
    Close #1
    '****************************************************************************************************************************
    Termometro1.Visible = False
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Fim da Manutenção ...", vbExclamation, "Atenção ! ! !"
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    If OkGeral = True Then
       FrmReadMe.Show
    Else
       Unload Me
    End If
End Sub
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub ListaTipo_Click()
    ChkFuncionarios.Visible = False
    For A = 0 To ListaTipo.ListCount - 1
        If Left(ListaTipo.List(A), 2) = "10" Then
            ChkFuncionarios.Visible = True
        End If
    Next A
    If ChkFuncionarios.Visible = False Then
       ChkFuncionarios.Value = 0
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    On Error Resume Next
    FrmVarExportarPdv.Show
End Sub

