VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivSpedReinfRel 
   Caption         =   "Relatório da EFD-REINF-Escrituração Fiscal Digital das Retenções"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   405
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
   Icon            =   "FrmLivSpedReinfRel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11500
      Begin VB.CommandButton CmdImpCancel 
         Height          =   1000
         Left            =   6060
         Picture         =   "FrmLivSpedReinfRel.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   5000
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   1000
         Left            =   390
         Picture         =   "FrmLivSpedReinfRel.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5000
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5460
         Top             =   4020
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame FraData 
         Height          =   525
         Left            =   3360
         TabIndex        =   1
         Top             =   2250
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   926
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
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   870
            MaxLength       =   10
            TabIndex        =   3
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2790
            MaxLength       =   10
            TabIndex        =   5
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
            Height          =   210
            Left            =   120
            TabIndex        =   2
            Top             =   180
            Width           =   630
         End
         Begin VB.Label LblData_A 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2490
            TabIndex        =   4
            Top             =   180
            Width           =   120
         End
      End
   End
End
Attribute VB_Name = "FrmLivSpedReinfRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = TblWorkEmp("Data")
    '****************************************************************************************************************************
    TxtDataMin.SetFocus
    '****************************************************************************************************************************
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Periodo       VARCHAR2(50) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,Periodo)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("PERIODO:" + TxtDataMin + " A " + TxtDataMax)
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivReinfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivReinfRel AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " G.Empresa," + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " G.Data," + Chr(13)
    SQL = SQL + " G.TipoMovimento," + Chr(13)
    SQL = SQL + " T.Nome AS TipoMovimentoNome," + Chr(13)
    SQL = SQL + " G.Documento||'-'||G.DocumentoEspecie AS Documento," + Chr(13)
    SQL = SQL + " G.DocumentoEmitente AS Fornecedor," + Chr(13)
    SQL = SQL + " F.Razao," + Chr(13)
    SQL = SQL + " F.CnpjCpf," + Chr(13)
    SQL = SQL + " C.Uf AS FornecedorUF," + Chr(13)
    SQL = SQL + " G.ValorTotal AS vlrTotalBruto," + Chr(13)
    SQL = SQL + " G.ValorTotal AS vlrTotalBaseRet," + Chr(13)
    SQL = SQL + " V.Valor AS vlrTotalRetPrinc" + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_RETENCOES" + Link + " V," + Chr(13)
    SQL = SQL + "       EstGems G," + Chr(13)
    SQL = SQL + "       CadFornecedor F," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CEP C" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
   'SQL = SQL + " AND   substr(G.RegFiscal,3,8) = LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
    SQL = SQL + " AND   RegFiscal = 'ER'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN('02','04','05')" + Chr(13)
   'SQL = SQL + " AND   SUBSTR(G.Cfop,2)= " + MSqlStr("933") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN('1','2')" + Chr(13)
    SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   F.Tipo =  '11'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivReInf.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivReInf.rpt") Then Sql_LivReInf
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_LivReInf()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivReinfRel.Empresa," + Chr(13)
    SQL = SQL + "     LivReinfRel.Registro," + Chr(13)
    SQL = SQL + "     LivReinfRel.Data," + Chr(13)
    SQL = SQL + "     LivReinfRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivReinfRel.TipoMovimentoNome," + Chr(13)
    SQL = SQL + "     LivReinfRel.Documento," + Chr(13)
    SQL = SQL + "     LivReinfRel.Razao," + Chr(13)
    SQL = SQL + "     LivReinfRel.CnpjCpf," + Chr(13)
    SQL = SQL + "     LivReinfRel.FornecedorUf," + Chr(13)
    SQL = SQL + "     LivReinfRel.VlrTotalBruto," + Chr(13)
    SQL = SQL + "     LivReinfRel.VlrTotalBaseRet," + Chr(13)
    SQL = SQL + "     LivReinfRel.VlrTotalReTpRinc," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivReinfRel LivReinfRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivReinfRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Empresa = CadEmpresa.Codigo" + Chr(13)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


