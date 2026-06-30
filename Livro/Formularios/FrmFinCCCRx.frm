VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinCCCRx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação do Sistema de Cartões de Crédito"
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
   Icon            =   "FrmFinCCCRx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11298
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   225
         Left            =   180
         Top             =   5040
         Visible         =   0   'False
         Width           =   10860
         _ExtentX        =   19156
         _ExtentY        =   397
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
         Picture         =   "FrmFinCCCRx.frx":030A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.CommandButton CmdVer 
         Caption         =   "&Visualizar Documentos Baixados "
         Height          =   1035
         Left            =   300
         Picture         =   "FrmFinCCCRx.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Visualizar Documentos a Importar "
         Top             =   3690
         Visible         =   0   'False
         Width           =   4305
      End
      Begin VB.ListBox ListaData 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3420
         Left            =   5550
         TabIndex        =   6
         Top             =   1185
         Width           =   2300
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2910
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   8
         Top             =   1785
         Width           =   1140
      End
      Begin VB.TextBox TxtLote 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   2910
         MaxLength       =   6
         TabIndex        =   4
         Top             =   1395
         Width           =   720
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   915
         Left            =   180
         Picture         =   "FrmFinCCCRx.frx":0BF0
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5415
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   885
         Left            =   6140
         Picture         =   "FrmFinCCCRx.frx":14BA
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5430
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   705
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   1244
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
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Este módulo importa do Controle de Cartões de Crédito e Débito"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   90
            TabIndex        =   2
            Top             =   150
            Width           =   10905
         End
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3000
         Left            =   8700
         Picture         =   "FrmFinCCCRx.frx":17C4
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   2505
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Data Pagamento :     "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   350
         TabIndex        =   7
         Top             =   1785
         Width           =   1755
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "DATAS NÃO EFETIVADAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   5550
         TabIndex        =   5
         Top             =   990
         Width           =   2300
      End
      Begin VB.Label LblLote 
         AutoSize        =   -1  'True
         Caption         =   "&Lote :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   350
         TabIndex        =   3
         Top             =   1395
         Width           =   465
      End
   End
End
Attribute VB_Name = "FrmFinCCCRx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Titulo As String
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    DoEvents
    TxtData = ""
    CarregaData
End Sub
Private Sub CarregaData()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaData.Clear
    '****************************************************************************************************************************
    SQL = " SELECT C.Data AS Data FROM CccCartaoBaixa C,CadBanco B " + Chr(13)
    SQL = SQL + " WHERE C.FinanceiroOk IS NULL " + Chr(13)
    SQL = SQL + " AND   C.Banco = B.Codigo " + Chr(13)
    SQL = SQL + " AND   B.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   C.Data >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 90) + Chr(13)
    SQL = SQL + " GROUP BY C.Data " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaData.AddItem ("  " + Format(TblCons("Data"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaData_DblClick()
    DataSelecao = Trim(ListaData)
    TxtData = Trim(ListaData)
    CmdVer.Visible = True
End Sub
Private Sub CmdImpOK_Click()
     '****************************************************************************************************************************
     If TxtLote = "" Then TxtLote.SetFocus: Exit Sub
     '****************************************************************************************************************************
     If TxtData = "" Then TxtLote.SetFocus: Exit Sub
     '****************************************************************************************************************************
     Dim Mult As Boolean
     Dim Cpo(99) As String
     Dim CpoDad As String
     Dim CpoMas(99) As String
     Dim CpoTxt(99) As String
     Dim CpoOk As Boolean
     '****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
     Arquivo.BeginTrans
     '****************************************************************************************************************************
     SQL = " SELECT MAX(FinMovimento.Registro) AS  Registro FROM FinMovimento"
     Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
     If IsNull(TblFinMovimento("Registro")) Then
         Registro = "0"
     Else
         Registro = CStr(Val(TblFinMovimento("Registro")))
     End If
     Set TblFinMovimento = Nothing
     '****************************************************************************************************************************
     SQL = " SELECT C.* FROM CccCartaoBaixa C,CadBanco B " + Chr(13)
     SQL = SQL + " WHERE C.Banco = B.Codigo " + Chr(13)
     SQL = SQL + " AND   B.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   C.FinanceiroOk IS NULL " + Chr(13)
     SQL = SQL + " AND   C.Banco  IS NOT NULL " + Chr(13)
     SQL = SQL + " AND   C.Data = " + MSqlDat(TxtData) + Chr(13)
     '****************************************************************************************************************************
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Max = PSqlCount(SQL)
     Termometro.Value = 0
     '****************************************************************************************************************************
     Set TblCCC = AbreTabela.SqlSELECT(SQL)
     If Not (TblCCC.EOF) Then
         TblCCC.MoveFirst
         RegImp = 0
         '************************************************************************************************************************
         While Not (TblCCC.EOF)
             '********************************************************************************************************************
             SQL = " SELECT Empresa FROM CadBanco WHERE Codigo = " + MSqlStr(TblCCC("Banco"))
             Set TblConsBco = AbreTabela.SqlSELECT(SQL)
             EmpresaFinanceiro = TblConsBco("Empresa")
             Set TblConsBco = Nothing
             '********************************************************************************************************************
             Termometro.Value = Termometro.Value + 1: DoEvents
             '********************************************************************************************************************
             Registro = MFormat(Registro + 1, "######")
             '********************************************************************************************************************
             Me.Caption = "Efetivando Documentos : " + Registro + " " + TblCCC("Registro") + " " + TblCCC("Banco") + " " + MFormat(TblCCC("TipoMovimento"), "###")
             '********************************************************************************************************************
             Bruto = TblCCC("Valor") + TblCCC("Taxa")
             Taxa = TblCCC("Taxa")
             '********************************************************************************************************************
             SQL = "UPDATE CccCartaoBaixa Set " + Chr(13)
             SQL = SQL + " FinanceiroOk  = " + MSqlStr("X") + "," + Chr(13)
             SQL = SQL + " Financeiro = " + MSqlStr(Registro) + Chr(13)
             SQL = SQL + " WHERE Registro = " + MSqlStr(TblCCC("Registro"))
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = "UPDATE CccCartao Set " + Chr(13)
             SQL = SQL + " FinanceiroOk  = " + MSqlStr("X") + "," + Chr(13)
             SQL = SQL + " Financeiro = " + MSqlStr(Registro) + Chr(13)
             SQL = SQL + " WHERE RegBaixa = " + MSqlStr(TblCCC("Registro"))
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             SQL = " SELECT Contabil " + Chr(13)
             SQL = SQL + " FROM  CadBanco " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + AspTip + TblCCC("Banco") + AspTip
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Debite = TblCons("Contabil")
             Set TblCons = Nothing
             '********************************************************************************************************************
             SQL = " SELECT  Contabil " + Chr(13)
             SQL = SQL + " FROM  CadBanco " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + MSqlStr("910")
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Credite = TblCons("Contabil")
             Set TblCons = Nothing
             '********************************************************************************************************************
             Historico = Trim(TblCCC("Historico")) + "  CARTÕES RECEBIDOS NESTA DATA"
             If Taxa > 0 Then
                 Historico = Historico + "   VR.DA TAXA R$ " + Trim(MFormat(Taxa, "9999.99#,##"))
             End If
             '********************************************************************************************************************
             NCpo = 0
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaFinanceiro: CpoMas(NCpo) = "##"
             NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TblCCC("Banco"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
             NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro + "-CC": CpoMas(NCpo) = "A10"
             NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Bruto: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(Bruto): CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = "0000000": CpoMas(NCpo) = "#######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
             NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "910": CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CARTAO": CpoMas(NCpo) = "A10"
             '********************************************************************************************************************
             RegImp = RegImp + 1
             '********************************************************************************************************************
             SQL = "INSERT INTO FinMovimento(" + Chr(13)
             CpoOk = False
             For A = 1 To NCpo
                 If Trim(CpoTxt(A)) <> "" Then
                     If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                     CpoOk = True
                     SQL = SQL + Cpo(A)
                 End If
             Next A
             SQL = SQL + " )" + Chr(13)
             SQL = SQL + "VALUES( " + Chr(13)
             CpoOk = False
             For A = 1 To NCpo
                 If Trim(CpoTxt(A)) <> "" Then
                     If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                     CpoOk = True
                     If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                         MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                         CpoDad = AspTip + Trim(MascRet) + AspTip
                         SQL = SQL + CpoDad
                     End If
                     If Left(CpoMas(A), 1) = "A" Then
                         CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                         CpoDad = AspTip + CpoTxt(A) + AspTip
                         SQL = SQL + CpoDad
                     End If
                     If CpoMas(A) = "##/##/####" Then
                         MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                         CpoDad = MascRetSql
                         SQL = SQL + CpoDad
                     End If
                 End If
             Next A
             SQL = SQL + " )" + Chr(13)
             AbreTabela.SqlSELECT (SQL)
             '********************************************************************************************************************
             ' CREDITO DO Banco 910
             '********************************************************************************************************************
             Registro = MFormat(Registro + 1, "######")
             '********************************************************************************************************************
             NCpo = 0
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = "01": CpoMas(NCpo) = "##"
             NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = "910": CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
             NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro + "-CC": CpoMas(NCpo) = "A10"
             NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Bruto: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(Bruto): CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "C": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = "0000000": CpoMas(NCpo) = "#######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
             NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = TblCCC("Banco"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CARTAO": CpoMas(NCpo) = "A10"
             '********************************************************************************************************************
             RegImp = RegImp + 1
             '********************************************************************************************************************
             SQL = "INSERT INTO FinMovimento(" + Chr(13)
             CpoOk = False
             For A = 1 To NCpo
                 If Trim(CpoTxt(A)) <> "" Then
                     If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                     CpoOk = True
                     SQL = SQL + Cpo(A)
                 End If
             Next A
             SQL = SQL + " )" + Chr(13)
             SQL = SQL + "VALUES( " + Chr(13)
             CpoOk = False
             For A = 1 To NCpo
                 If Trim(CpoTxt(A)) <> "" Then
                     If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                     CpoOk = True
                     If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                         MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                         CpoDad = AspTip + Trim(MascRet) + AspTip
                         SQL = SQL + CpoDad
                     End If
                     If Left(CpoMas(A), 1) = "A" Then
                         CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                         CpoDad = AspTip + CpoTxt(A) + AspTip
                         SQL = SQL + CpoDad
                     End If
                     If CpoMas(A) = "##/##/####" Then
                         MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                         CpoDad = MascRetSql
                         SQL = SQL + CpoDad
                     End If
                 End If
             Next A
             SQL = SQL + " )" + Chr(13)
             AbreTabela.SqlSELECT (SQL)
             If Taxa > 0 Then
                 '****************************************************************************************************************
                 SQL = " SELECT NVL(TipoMovimento,'000') AS TipoMovimento FROM CccStatusTipo"
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 TipoMovimentoTaxa = TblCons(0)
                 Set TblCons = Nothing
                 '****************************************************************************************************************
                 SQL = " SELECT Credite, Nome " + Chr(13)
                 SQL = SQL + " FROM CadTipoMovimento " + Chr(13)
                 SQL = SQL + " WHERE  Codigo = " + MSqlStr(TipoMovimentoTaxa)
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 Credite = TblCons("Credite")
                 Historico = ""
                 If Not (IsNull(TblCons("Nome"))) Then
                     Historico = Historico + Trim(TblCons("Nome")) + "  CARTÕES RECEBIDOS NESTA DATA VR.BRUTO R$ " + Trim(MFormat(Bruto, "9999.99#,##"))
                 End If
                 Set TblCons = Nothing
                 '****************************************************************************************************************
                 ' CREDITO DA TAXA
                 '****************************************************************************************************************
                 Registro = MFormat(Registro + 1, "######")
                 '****************************************************************************************************************
                 NCpo = 0
                 '****************************************************************************************************************
                 NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                 '****************************************************************************************************************
                 NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaFinanceiro: CpoMas(NCpo) = "##"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TblCCC("Banco"): CpoMas(NCpo) = "###"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
                 NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = MVal(TblCCC("TipoMovimento")): CpoMas(NCpo) = "###"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro + "-TX": CpoMas(NCpo) = "A10"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Taxa: CpoMas(NCpo) = "999999999999#.##"
                 NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(Taxa): CpoMas(NCpo) = "999999999999#.##"
                 NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "C": CpoMas(NCpo) = "A1"
                 NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = "0000000": CpoMas(NCpo) = "#######"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCCC("Data"): CpoMas(NCpo) = "##/##/####"
                 NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                 NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
                 NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "000": CpoMas(NCpo) = "###"
                 NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                 NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CARTAO": CpoMas(NCpo) = "A10"
                 '****************************************************************************************************************
                 RegImp = RegImp + 1
                 '****************************************************************************************************************
                 SQL = "INSERT INTO FinMovimento(" + Chr(13)
                 CpoOk = False
                 For A = 1 To NCpo
                     If Trim(CpoTxt(A)) <> "" Then
                         If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                         CpoOk = True
                         SQL = SQL + Cpo(A)
                     End If
                 Next A
                 SQL = SQL + " )" + Chr(13)
                 SQL = SQL + "VALUES( " + Chr(13)
                 CpoOk = False
                 For A = 1 To NCpo
                     If Trim(CpoTxt(A)) <> "" Then
                         If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                         CpoOk = True
                         If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                             MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                             CpoDad = AspTip + Trim(MascRet) + AspTip
                             SQL = SQL + CpoDad
                         End If
                         If Left(CpoMas(A), 1) = "A" Then
                             CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                             CpoDad = AspTip + CpoTxt(A) + AspTip
                             SQL = SQL + CpoDad
                         End If
                         If CpoMas(A) = "##/##/####" Then
                             MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                             CpoDad = MascRetSql
                             SQL = SQL + CpoDad
                         End If
                     End If
                 Next A
                 SQL = SQL + " )" + Chr(13)
                 AbreTabela.SqlSELECT (SQL)
             End If
             '********************************************************************************************************************
             TblCCC.MoveNext
         Wend
     End If
     '********************************************************************************************************************************
     Set TblCCC = Nothing
     '********************************************************************************************************************************
     Arquivo.CommitTrans
     '********************************************************************************************************************************
     Screen.MousePointer = 0
     '********************************************************************************************************************************
     Me.Hide
     '********************************************************************************************************************************
     If RegImp <> 0 Then
         MsgBox "Foram importados " + CStr(RegImp) + " Registro(s) ...", vbExclamation, "Atenção !!!"
     Else
         MsgBox "Não foi importado nenhum registro ...", vbExclamation, "Atenção !!!"
     End If
     '********************************************************************************************************************************
     Unload Me
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote = "000003"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub CmdVer_Click()
    Screen.MousePointer = vbHourglass
    Open "C:\Linner\Video" For Output As #1
    Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Print #1, "REGISTRO  OPERADORA POS CARTÃO                         EMPRESA  ENTRADA   EMISSÃO  VENCTO RECEBIMTO VR.RECEBIDO Banco PAGAMENTO"
    Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------------"
    SQL = " SELECT * FROM CccCartao " + Chr(13)
    SQL = SQL + " WHERE RegBaixa IN (SELECT C.Registro FROM CccCartaoBaixa C,CadBanco B" + Chr(13)
    SQL = SQL + "                    WHERE C.FinanceiroOk IS NULL " + Chr(13)
    SQL = SQL + "                    AND   C.Banco = B.Codigo " + Chr(13)
    SQL = SQL + "                    AND   B.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   C.Data = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + "                    )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Total = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, TblCons("Registro"); "      ";
            Print #1, TblCons("Operadora"); " ";
            Print #1, MLeftSt(MNull(TblCons("Pos")), 3); "     ";
            Print #1, MLeftSt(MNull(TblCons("Cartao")), 32); "  ";
            Print #1, TblCons("Loja"); "    ";
            Print #1, Format(TblCons("Entrada"), "DD/MM/YY"); " ";
            Print #1, Format(TblCons("Emissao"), "DD/MM/YY"); " ";
            Print #1, Format(TblCons("Vencimento"), "DD/MM/YY"); " ";
            Print #1, Format(TblCons("Recebimento"), "DD/MM/YY"); "    ";
            Print #1, MFormat(TblCons("Valor"), "9999999#,##"); " ";
            SQL = " SELECT Nome FROM CadBanco"
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Banco"))
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            Print #1, TblCons("Banco"); "-"; MLeftSt(TblConsVinc("Nome"), 30)
            Set TblConsVinc = Nothing
            Total = Total + TblCons("Valor")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Print #1, "                                                                                                 TOTAL " + MFormat(Total, "9999999#,##")
    Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Close #1
    FrmReadMe.Show
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

