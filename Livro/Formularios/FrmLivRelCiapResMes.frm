VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelCiapResMes 
   Caption         =   "Resumo Mensal do Ciap - Modelo C"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmLivRelCiapResMes.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6285
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11385
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   795
         Left            =   5580
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   5130
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelCiapResMes.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   795
         Left            =   600
         TabIndex        =   2
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5130
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelCiapResMes.frx":0624
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   0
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
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "CONTROLE DE CRÉDITO DE ICMS DO ATIVO PERMANENTE (CIAP) MODELO C"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   960
         TabIndex        =   3
         Top             =   1620
         Width           =   4815
      End
      Begin VB.Image Image1 
         Height          =   2595
         Left            =   7380
         Picture         =   "FrmLivRelCiapResMes.frx":093E
         Stretch         =   -1  'True
         Top             =   1050
         Width           =   2925
      End
   End
End
Attribute VB_Name = "FrmLivRelCiapResMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '*********************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_" + "LivCiapResMes"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_" + "LivCiapResMes AS" + Chr(13)
    SQL = SQL + " SELECT F.Empresa AS Empresa," + Chr(13)
    SQL = SQL + "  Fi.MesAno AS Mes," + Chr(13)
    SQL = SQL + "  Fi.VrSaidas AS Tributadas," + Chr(13)
    SQL = SQL + "  Fi.VrSaidasEscriturada AS TotalSaidas," + Chr(13)
    SQL = SQL + "  Fi.Fator AS CoeFiciente," + Chr(13)
    SQL = SQL + "  BI.Base AS Saldo," + Chr(13)
    SQL = SQL + "  '1/48' AS FraCao," + Chr(13)
    SQL = SQL + "  BI.ValorCreditadoOk AS Credito" + Chr(13)
    SQL = SQL + " FROM LivCiapFatorItem Fi," + Chr(13)
    SQL = SQL + "  LivCiapFator F," + Chr(13)
    SQL = SQL + "  LivCiapCafItem BI," + Chr(13)
    SQL = SQL + "  LivCiapCaf B" + Chr(13)
    SQL = SQL + " WHERE B.Registro = BI.Registro" + Chr(13)
    SQL = SQL + " AND F.Codigo=Fi.Codigo" + Chr(13)
    SQL = SQL + " AND B.TabelaFator = F.Codigo" + Chr(13)
    SQL = SQL + " AND F.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND FI.EMPRESA = F.EMPRESA" + Chr(13)
    SQL = SQL + " AND FI.EMPRESA = BI.EMPRESA" + Chr(13)
    SQL = SQL + " AND FI.MESANO = BI.MESANO"
    AbreTabela.SqlSELECT (SQL)
   '*********************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_" + "LivCiapResMC"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_" + "LivCiapResMC AS" + Chr(13)
    SQL = SQL + " SELECT I.Empresa," + Chr(13)
    SQL = SQL + "  I.Registro," + Chr(13)
    SQL = SQL + "  C.AquiSicAo," + Chr(13)
    SQL = SQL + "  C.Documento," + Chr(13)
    SQL = SQL + "  C.Descricao," + Chr(13)
    SQL = SQL + "  C.VrBase AS ValorApropriacao," + Chr(13)
    SQL = SQL + "  I.ValorCredito, " + Chr(13)
    SQL = SQL + "  (NVL(I.ValorCredito,0)-NVL(I.ValorCreditoOk,0)) AS Saldo" + Chr(13)
    SQL = SQL + " FROM LivCiapCaf I," + Chr(13)
    SQL = SQL + "  CafBens C" + Chr(13)
    SQL = SQL + " WHERE I.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND I.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND C.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
   '*********************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "LivCiapResMes.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = Me.Caption
    Imprimir.Action = 1
    Screen.MousePointer = 0
    
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


