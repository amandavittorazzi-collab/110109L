VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivDirBi 
   Caption         =   "DIRBI - Declaração de Incentivos, Renúncias, Benefícios e Imunidades de Natureza Tributária"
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
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6435
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11351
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
      Begin VB.OptionButton OptRel 
         Caption         =   "NATREC"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   6720
         TabIndex        =   6
         Top             =   4500
         Width           =   2625
      End
      Begin VB.OptionButton OptRel 
         Caption         =   "NCM"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   2670
         TabIndex        =   5
         Top             =   4500
         Value           =   -1  'True
         Width           =   2625
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&Ok"
         Height          =   700
         Left            =   500
         Picture         =   "FrmLivDirBi.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5460
         Width           =   5000
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   700
         Left            =   6000
         Picture         =   "FrmLivDirBi.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5460
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5550
         Top             =   5610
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
      Begin VB.Label LblEmpresa 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "EMPRESA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   27.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   630
         Left            =   4410
         TabIndex        =   7
         Top             =   3210
         Width           =   2760
      End
      Begin VB.Label LblMesAno 
         AutoSize        =   -1  'True
         Caption         =   "00/0000"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   27.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   630
         Left            =   4710
         TabIndex        =   4
         Top             =   2190
         Width           =   2040
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Caption         =   "ESTE RELATÓRIO SOMENTE DEVERÁ SER EMITIDO APOS A APURAÇÃO FEITA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1965
         Left            =   2010
         TabIndex        =   3
         Top             =   330
         Width           =   7515
      End
   End
End
Attribute VB_Name = "FrmLivDirBi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim MMAA As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblMesAno = Format(TblWorkEmp("Data"), "MM/YYYY")
    MMAA = Format(TblWorkEmp("Data"), "MMYY")
    '*****************************************************************************************************************************
    On Error Resume Next
    If TabelaExiste("LIVSPEDPISCOFINSAPUR" + MMAA) = True Then
        SQL = " SELECT DISTINCT Empresa " + Chr(13)
        SQL = SQL + " FROM LIVSPEDPISCOFINSAPUR" + MMAA + Chr(13)
        Set TblLivCons = AbreTabela.SqlSELECT(SQL)
        If TblLivCons.EOF Then LblEmpresa = "NÃO EXISTE APURAÇÃO": Set TblLivCons = Nothing: Exit Sub
        If TblLivCons("Empresa") = "00" Then LblEmpresa = "EMPRESA CONSOLIDADA": Set TblLivCons = Nothing: Exit Sub
        If TblLivCons("Empresa") <> "00" Then LblEmpresa = "EMPRESA " + TblLivCons("Empresa"): Set TblLivCons = Nothing: Exit Sub
        Set TblLivCons = Nothing
    Else
        LblEmpresa = "NÃO EXISTE APURAÇÃO"
    End If
    '*****************************************************************************************************************************
    On Error GoTo 0
    '*****************************************************************************************************************************
End Sub
Private Sub CmdOk_Click()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivDirBIRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If OptRel(0).Value = True Then
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDirBIRel AS" + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + "        P.DIP AS NCM," + Chr(13)
        SQL = SQL + "        P.EXCECAO," + Chr(13)
        SQL = SQL + "        SUM(A.TOTAL) AS VALORCONTABIL," + Chr(13)
        SQL = SQL + "        SUM(A.BASEPIS) AS BASEPIS," + Chr(13)
        SQL = SQL + "        SUM(ROUND(A.TOTAL * 1.65 / 100,2)) AS PIS," + Chr(13)
        SQL = SQL + "        SUM(A.BASECOFINS) AS BASECOFINS," + Chr(13)
        SQL = SQL + "        SUM(ROUND(A.TOTAL * 7.6 / 100,2)) AS COFINS " + Chr(13)
        SQL = SQL + " FROM LIVSPEDPISCOFINSAPUR" + MMAA + " A," + Chr(13)
        SQL = SQL + "      CADPRODUTO P" + Chr(13)
        SQL = SQL + " WHERE A.PRODUTO = P.REFERENCIA" + Chr(13)
        SQL = SQL + " AND   A.CSTPIS BETWEEN '02' AND '49'" + Chr(13)
       'SQL = SQL + " AND   NVL(P.EXCECAO,'0') <> 0
        SQL = SQL + " GROUP BY  " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + "           P.DIP," + Chr(13)
        SQL = SQL + "           P.EXCECAO" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************
        SQL = " UPDATE T" + UsuarioCodigo + "_LivDirBIRel SET " + Chr(13)
        SQL = SQL + " BASEPIS = VALORCONTABIL ," + Chr(13)
        SQL = SQL + " BASECOFINS = VALORCONTABIL " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If OptRel(1).Value = True Then
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDirBIRel AS" + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + "        P.NATREC AS CODIGO," + Chr(13)
       'SQL = SQL + "        P.EXCECAO," + Chr(13)
        SQL = SQL + "        SUM(A.TOTAL) AS VALORCONTABIL," + Chr(13)
        SQL = SQL + "        SUM(A.BASEPIS) AS BASEPIS," + Chr(13)
        SQL = SQL + "        SUM(ROUND(A.TOTAL * 1.65 / 100,2)) AS PIS," + Chr(13)
        SQL = SQL + "        SUM(A.BASECOFINS) AS BASECOFINS," + Chr(13)
        SQL = SQL + "        SUM(ROUND(A.TOTAL * 7.6 / 100,2)) AS COFINS " + Chr(13)
        SQL = SQL + " FROM LIVSPEDPISCOFINSAPUR" + MMAA + " A," + Chr(13)
        SQL = SQL + "      CADPRODUTO P" + Chr(13)
        SQL = SQL + " WHERE A.PRODUTO = P.REFERENCIA" + Chr(13)
        SQL = SQL + " AND   A.CSTPIS BETWEEN '02' AND '49'" + Chr(13)
       'SQL = SQL + " AND   NVL(P.EXCECAO,'0') <> 0
        SQL = SQL + " GROUP BY  " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + "           P.NATREC " + Chr(13)
       'SQL = SQL + "           P.EXCECAO" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************
        SQL = " ALTER TABLE  T" + UsuarioCodigo + "_LivDirBIRel ADD (NatRec VARCHAR2(100))"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************
        SQL = " UPDATE T" + UsuarioCodigo + "_LivDirBIRel SET " + Chr(13)
        SQL = SQL + " BASEPIS = VALORCONTABIL ," + Chr(13)
        SQL = SQL + " BASECOFINS = VALORCONTABIL " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "SELECT Codigo" + Chr(13)
        SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivDirBIRel" + Chr(13)
        Set TblLivCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblLivCons.EOF) Then
            TblLivCons.MoveFirst
            While Not (TblLivCons.EOF)
                '*****************************************************************************************************************
                SQL = "SELECT NatRec" + Chr(13)
                SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ProdutosNatRec" + Link + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblLivCons("Codigo"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                '*****************************************************************************************************************
                SQL = " UPDATE T" + UsuarioCodigo + "_LivDirBIRel SET NatRec = " + MSqlStr(Left(TblCons("NatRec"), 90))
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblLivCons("Codigo"))
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblLivCons.MoveNext
            Wend
        End If
        Set TblLivCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    If OptRel(0).Value = True Then
        Imprimir.ReportFileName = CaminhoRelatorio + "LivDirBI.Rpt"
        '*************************************************************************************************************************
        Sql_LivDirBI
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If OptRel(1).Value = True Then
        Imprimir.ReportFileName = CaminhoRelatorio + "LivDirBINatRec.Rpt"
        '*************************************************************************************************************************
        Sql_LivDirBINatRec
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub Sql_LivDirBI()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.NCM," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.EXCECAO," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.VALORCONTABIL," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.BASEPIS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.PIS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.BASECOFINS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.COFINS," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CODIGO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.NOME," + Chr(13)
    SQL = SQL + "     CADEMPRESA.ENDERECO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CEP," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CNPJ," + Chr(13)
    SQL = SQL + "     CADEMPRESA.IE," + Chr(13)
    SQL = SQL + "     CADEMPRESA.BAIRRO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.NUMERO," + Chr(13)
    SQL = SQL + "     WORKEMPREL.DATA," + Chr(13)
    SQL = SQL + "     CEPEMPRESA.NOME," + Chr(13)
    SQL = SQL + "     CEPEMPRESA.UF" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LIVDIRBIREL LIVDIRBIREL," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WORKEMPREL WORKEMPREL," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CADEMPRESA CADEMPRESA," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CEP CEPEMPRESA" + Chr(13)
    SQL = SQL + " WHERE LIVDIRBIREL.EMPRESA = CADEMPRESA.CODIGO" + Chr(13)
    SQL = SQL + " AND   LIVDIRBIREL.EMPRESA = WORKEMPREL.EMPRESA" + Chr(13)
    SQL = SQL + " AND   CADEMPRESA.CEP = CEPEMPRESA.CODIGO" + Chr(13)
    SQL = SQL + " ORDER BY LIVDIRBIREL.NCM ASC" + Chr(13)
End Sub
Private Sub Sql_LivDirBINatRec()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.CODIGO," + Chr(13)
   'SQL = SQL + "     LIVDIRBIREL.EXCECAO," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.VALORCONTABIL," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.BASEPIS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.PIS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.BASECOFINS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.COFINS," + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.NATREC," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CODIGO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.NOME," + Chr(13)
    SQL = SQL + "     CADEMPRESA.ENDERECO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CEP," + Chr(13)
    SQL = SQL + "     CADEMPRESA.CNPJ," + Chr(13)
    SQL = SQL + "     CADEMPRESA.IE," + Chr(13)
    SQL = SQL + "     CADEMPRESA.BAIRRO," + Chr(13)
    SQL = SQL + "     CADEMPRESA.NUMERO," + Chr(13)
    SQL = SQL + "     WORKEMPREL.DATA," + Chr(13)
    SQL = SQL + "     CEPEMPRESA.NOME," + Chr(13)
    SQL = SQL + "     CEPEMPRESA.UF" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LIVDIRBIREL LIVDIRBIREL," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WORKEMPREL WORKEMPREL," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CADEMPRESA CADEMPRESA," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CEP CEPEMPRESA" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.EMPRESA = CADEMPRESA.CODIGO AND" + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.EMPRESA = WORKEMPREL.EMPRESA AND" + Chr(13)
    SQL = SQL + "     CADEMPRESA.CEP = CEPEMPRESA.CODIGO" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LIVDIRBIREL.CODIGO ASC" + Chr(13)
End Sub
Private Sub CmdCancelar_Click()
    Unload Me
End Sub



