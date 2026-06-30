VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContCtsForn 
   Caption         =   "Contas com CnpjCpf de Fornecedores Zerados"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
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
   Icon            =   "FrmContCtsForn.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Imprimir"
         Height          =   1000
         Left            =   570
         Picture         =   "FrmContCtsForn.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5000
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   5880
         Picture         =   "FrmContCtsForn.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5000
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
         Top             =   5850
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
         AutoSize        =   -1  'True
         Caption         =   "Contas com CnpjCpf de Fornecedores Zerados"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Left            =   690
         TabIndex        =   1
         Top             =   600
         Width           =   9780
      End
   End
End
Attribute VB_Name = "FrmContCtsForn"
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
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    CmdImpOK.SetFocus
End Sub
Private Sub CmdImpOK_Click()
    '*****************************************************************************************************************************
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM ContTxRxGrupo WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        For A = 1 To 10
            If UCase(TblCons("Tabela" + PFormat(A, "##"))) = UCase("VI_SL_FORNECEDORES") Then
                Grupo = TblCons("Grupo" + PFormat(A, "##"))
                Exit For
            End If
        Next A
    End If
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel (" + Chr(13)
    SQL = SQL + " Empresa        VARCHAR2(2) NOT NULL," + Chr(13)
    SQL = SQL + " Redutor        VARCHAR2(7) NOT NULL," + Chr(13)
    SQL = SQL + " Classificacao  VARCHAR2(13) NOT NULL," + Chr(13)
    SQL = SQL + " Descricao      VARCHAR2(50) NOT NULL," + Chr(13)
    SQL = SQL + " Codigo         VARCHAR2(6) NOT NULL," + Chr(13)
    SQL = SQL + " Contabilidade  VARCHAR2(20))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " INSERT INTO " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_ContPlanoRel " + Chr(13)
    SQL = SQL + " SELECT Empresa,Redutor,Classificacao,Descricao,SUBSTR(Contabilidade,1,6) AS Codigo,Contabilidade" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Classificacao,1,6)= " + MSqlStr(Grupo) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND SUBSTR(Contabilidade,7,14)= '00000000000000'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "ContPlanoForZer.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    Sql_ContPlanoForZer
    '*****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Sql_ContPlanoForZer()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContPlanoRel.Empresa," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Codigo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Contabilidade," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao ASC" + Chr(13)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    FrmContPlano.Show
End Sub


