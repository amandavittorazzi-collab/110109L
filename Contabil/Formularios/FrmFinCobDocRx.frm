VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinCobDocRx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação dos Depósitos de Cheques pelo Cobrança"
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
   Icon            =   "FrmFinCobDocRx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   30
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
         Height          =   3660
         Left            =   5580
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   1185
         Width           =   2300
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2910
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
         Picture         =   "FrmFinCobDocRx.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5415
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   885
         Left            =   6140
         Picture         =   "FrmFinCobDocRx.frx":0BD4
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
            Caption         =   "Este módulo importa do Cobrança os Cheques Depositados"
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
            Top             =   180
            Width           =   10905
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   225
         Left            =   300
         Top             =   5070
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
         Picture         =   "FrmFinCobDocRx.frx":0EDE
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Image Image2 
         Height          =   720
         Left            =   10380
         Picture         =   "FrmFinCobDocRx.frx":0EFA
         Stretch         =   -1  'True
         Top             =   4230
         Width           =   750
      End
      Begin VB.Image Image1 
         Height          =   3975
         Left            =   8880
         Picture         =   "FrmFinCobDocRx.frx":1204
         Stretch         =   -1  'True
         Top             =   990
         Width           =   2250
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Data :     "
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
         Left            =   850
         TabIndex        =   7
         Top             =   1785
         Width           =   735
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
         Left            =   850
         TabIndex        =   3
         Top             =   1395
         Width           =   465
      End
   End
End
Attribute VB_Name = "FrmFinCobDocRx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Titulo As String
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
    SQL = " SELECT Deposito FROM CobDoc " + Chr(13)
    SQL = SQL + " WHERE Deposito IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   FinanceiroOk IS NULL " + Chr(13)
    SQL = SQL + " AND   BancoFin  IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Deposito >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 90) + Chr(13)
    SQL = SQL + " GROUP BY Deposito" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaData.AddItem ("  " + Format(TblCons("Deposito"), "DD/MM/YYYY"))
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
     SQL = " SELECT D.BancoFin AS BancoFin," + Chr(13)
     SQL = SQL + " D.TipoMovimento AS TipoMovimento," + Chr(13)
     SQL = SQL + " D.Especie AS Especie," + Chr(13)
     SQL = SQL + " D.Deposito AS Deposito," + Chr(13)
     SQL = SQL + " B.Empresa AS Empresa" + Chr(13)
     SQL = SQL + " FROM CobDoc D,CadBanco B" + Chr(13)
     SQL = SQL + " WHERE D.BancoFin = B.Codigo" + Chr(13)
     SQL = SQL + " AND   D.Deposito IS NOT NULL " + Chr(13)
     SQL = SQL + " AND   D.FinanceiroOk IS NULL " + Chr(13)
     SQL = SQL + " AND   D.BancoFin  IS NOT NULL " + Chr(13)
     SQL = SQL + " AND   D.Deposito = " + MSqlDat(TxtData) + Chr(13)
     SQL = SQL + " GROUP BY D.BancoFin," + Chr(13)
     SQL = SQL + " D.TipoMovimento," + Chr(13)
     SQL = SQL + " D.Especie," + Chr(13)
     SQL = SQL + " D.Deposito," + Chr(13)
     SQL = SQL + " B.Empresa"
     '****************************************************************************************************************************
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Max = PSqlCount(SQL)
     Termometro.Value = 0
     '****************************************************************************************************************************
     Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
     If Not (TblCobDoc.EOF) Then
         TblCobDoc.MoveFirst
         RegImp = 0
         '************************************************************************************************************************
         While Not (TblCobDoc.EOF)
             '********************************************************************************************************************
             Termometro.Value = Termometro.Value + 1: DoEvents
             '********************************************************************************************************************
             Registro = MFormat(Registro + 1, "######")
             '********************************************************************************************************************
             EmpresaFinanceiro = TblCobDoc("Empresa")
             BancoFinanceiro = TblCobDoc("BancoFin")
             '********************************************************************************************************************
             Me.Caption = "Efetivando Documentos : " + Registro + " " + BancoFinanceiro + " " + TblCobDoc("TipoMovimento") + " " + TblCobDoc("Especie")
             '********************************************************************************************************************
             SQL = " SELECT SUM(Valor) FROM CobDoc" + Chr(13)
             SQL = SQL + " WHERE Deposito IS NOT NULL " + Chr(13)
             SQL = SQL + " AND   FinanceiroOk IS NULL " + Chr(13)
             SQL = SQL + " AND   BancoFin  IS NOT NULL " + Chr(13)
             SQL = SQL + " AND   TipoMovimento = " + MSqlStr(TblCobDoc("TipoMovimento")) + Chr(13)
             SQL = SQL + " AND   Especie = " + MSqlStr(TblCobDoc("Especie")) + Chr(13)
             SQL = SQL + " AND   Deposito = " + MSqlDat(TxtData) + Chr(13)
             SQL = SQL + " AND   NVL(Valor,0) >0 " + Chr(13)
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Liquido = MVal(TblCons(0))
             Set TblCons = Nothing
             If Liquido > 0 Then
                    '********************************************************************************************************************
                    SQL = "UPDATE CobDoc Set " + Chr(13)
                    SQL = SQL + " FinanceiroOk  = " + MSqlStr("X") + "," + Chr(13)
                    SQL = SQL + " FinanceiroReg = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + " WHERE Deposito IS NOT NULL " + Chr(13)
                    SQL = SQL + " AND   FinanceiroOk IS NULL " + Chr(13)
                    SQL = SQL + " AND   BancoFin  IS NOT NULL " + Chr(13)
                    SQL = SQL + " AND   TipoMovimento = " + MSqlStr(TblCobDoc("TipoMovimento")) + Chr(13)
                    SQL = SQL + " AND   Especie = " + MSqlStr(TblCobDoc("Especie")) + Chr(13)
                    SQL = SQL + " AND   Deposito = " + MSqlDat(TxtData) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************************
                    SQL = " SELECT  Contabil " + Chr(13)
                    SQL = SQL + " FROM  CadBanco " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + AspTip + TblCobDoc("BancoFin") + AspTip
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    Debite = TblCons("Contabil")
                    Set TblCons = Nothing
                    '********************************************************************************************************************
                    SQL = " SELECT  Contabil " + Chr(13)
                    SQL = SQL + " FROM  CadBanco " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr("900")
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    Credite = TblCons("Contabil")
                    Set TblCons = Nothing
                    '********************************************************************************************************************
                    SQL = " SELECT  Nome " + Chr(13)
                    SQL = SQL + " FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE  Codigo = " + MSqlStr(TblCobDoc("TipoMovimento"))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    Historico = ""
                    If Not (IsNull(TblCons("Nome"))) Then
                        Historico = Historico + Trim(TblCons("Nome")) + " " + TblCobDoc("Especie") + "S DIVERSOS NESTA DATA"
                    End If
                    Set TblCons = Nothing
                    '********************************************************************************************************************
                    NCpo = 0
                    '********************************************************************************************************************
                    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                    '********************************************************************************************************************
                    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaFinanceiro: CpoMas(NCpo) = "##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = BancoFinanceiro: CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCobDoc("Deposito"): CpoMas(NCpo) = "##/##/####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TblCobDoc("TipoMovimento"): CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblCobDoc("TipoMovimento"): CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro + "-" + TblCobDoc("Especie"): CpoMas(NCpo) = "A10"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Liquido: CpoMas(NCpo) = "999999999999#.##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(Liquido): CpoMas(NCpo) = "999999999999#.##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = "0000000": CpoMas(NCpo) = "#######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCobDoc("Deposito"): CpoMas(NCpo) = "##/##/####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
                    NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "900": CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "COBRANÇA": CpoMas(NCpo) = "A10"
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
                    ' CREDITO DO Banco 900
                    '********************************************************************************************************************
                    Registro = MFormat(Registro + 1, "######")
                    '********************************************************************************************************************
                    NCpo = 0
                    '********************************************************************************************************************
                    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                    '********************************************************************************************************************
                    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = "01": CpoMas(NCpo) = "##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = "900": CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TblCobDoc("Deposito"): CpoMas(NCpo) = "##/##/####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TblCobDoc("TipoMovimento"): CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblCobDoc("TipoMovimento"): CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro + "-" + TblCobDoc("Especie"): CpoMas(NCpo) = "A10"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Liquido: CpoMas(NCpo) = "999999999999#.##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = Abs(Liquido): CpoMas(NCpo) = "999999999999#.##"
                    NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "C": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = "0000000": CpoMas(NCpo) = "#######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TblCobDoc("Deposito"): CpoMas(NCpo) = "##/##/####"
                    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
                    NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = TblCobDoc("BancoFin"): CpoMas(NCpo) = "###"
                    NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                    NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "COBRANÇA": CpoMas(NCpo) = "A10"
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
             End If
             TblCobDoc.MoveNext
         Wend
     End If
     '****************************************************************************************************************************
     Set TblCobDoc = Nothing
     '****************************************************************************************************************************
     Arquivo.CommitTrans
     Screen.MousePointer = 0
     '****************************************************************************************************************************
     If RegImp <> 0 Then
         MsgBox "Foram importados " + CStr(RegImp) + " Registro(s) ...", vbExclamation, "Atenção !!!"
     Else
         MsgBox "Não foi importado nenhum registro ...", vbExclamation, "Atenção !!!"
     End If
     '****************************************************************************************************************************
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
