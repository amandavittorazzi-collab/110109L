VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContDctf 
   Caption         =   "DCTF (Declaração de Débitos e Créditos Tributários Federais)"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmContDctf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6405
      Left            =   -90
      TabIndex        =   0
      Top             =   -30
      Width           =   11535
      _Version        =   65536
      _ExtentX        =   20346
      _ExtentY        =   11298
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
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   240
         Picture         =   "FrmContDctf.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5220
         Width           =   5500
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   5760
         Picture         =   "FrmContDctf.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   5220
         Width           =   5500
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "Anual"
         Height          =   255
         Index           =   0
         Left            =   200
         TabIndex        =   10
         Top             =   2820
         Value           =   -1  'True
         Width           =   1245
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "1.Trimestre"
         Height          =   255
         Index           =   1
         Left            =   200
         TabIndex        =   11
         Top             =   3225
         Width           =   1245
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "2.Trimestre"
         Height          =   255
         Index           =   2
         Left            =   200
         TabIndex        =   12
         Top             =   3615
         Width           =   1245
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "3.Trimestre"
         Height          =   255
         Index           =   3
         Left            =   200
         TabIndex        =   13
         Top             =   4020
         Width           =   1245
      End
      Begin VB.OptionButton OptTrim 
         Caption         =   "4.Trimestre"
         Height          =   255
         Index           =   4
         Left            =   200
         TabIndex        =   14
         Top             =   4425
         Width           =   1245
      End
      Begin VB.Frame FraConta 
         Caption         =   "Conta Contábil"
         Height          =   4485
         Left            =   3810
         TabIndex        =   1
         Top             =   420
         Width           =   7500
         Begin VB.CommandButton CmdContaAdd 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   15.75
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   7150
            TabIndex        =   5
            Top             =   4050
            Width           =   285
         End
         Begin VB.TextBox TxtConta 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   100
            MaxLength       =   13
            TabIndex        =   3
            Top             =   4080
            Width           =   1350
         End
         Begin VB.ListBox ListaConta 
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
            Height          =   3360
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   2
            ToolTipText     =   "Duplo Click [Excluir]"
            Top             =   300
            Width           =   7300
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Incluir Contas  de Impostos Federais"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   315
            Left            =   100
            TabIndex        =   15
            Top             =   3780
            Width           =   7300
         End
         Begin VB.Label LblContaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1500
            TabIndex        =   4
            Top             =   4080
            Width           =   5600
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11220
         Top             =   6120
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "DCTF"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   48
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1080
         Left            =   240
         TabIndex        =   8
         Top             =   180
         Width           =   3255
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Declaração de Débitos e Créditos Tributários Federais"
         Height          =   450
         Left            =   870
         TabIndex        =   9
         Top             =   1650
         Width           =   2130
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2205
         Left            =   1470
         Picture         =   "FrmContDctf.frx":1A5E
         Stretch         =   -1  'True
         Top             =   2700
         Width           =   2205
      End
   End
End
Attribute VB_Name = "FrmContDctf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Me.Show
    '****************************************************************************************************************************
    DispConta
    '****************************************************************************************************************************
    TxtConta.SetFocus
End Sub
'********************************************************************************************************************************
'************************************* CONTA ************************************************************************************
'********************************************************************************************************************************
Private Sub TxtConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        FocoPoint = True
        Set Foco = Me.TxtConta
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    If TxtConta = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtConta) <> 0 Then
        MascTip = "#####-#": MascCpo = Right(TxtConta, 7): Mascara: TxtConta = MascRet
        DescricaoConta
    End If
End Sub
Private Sub DescricaoConta()
    If TxtConta = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaDescricao.Caption = MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "Conta Não é Elementar", vbExclamation, "Atenção!!!"
            LblContaDescricao.Caption = ""
            TxtConta.SetFocus
            Exit Sub
        End If
        TxtConta = MNull(TblCons("Classificacao"))
    Else
        LblContaDescricao.Caption = ""
        If TxtConta <> "" Then
            MsgBox "Conta Não Cadastrado", vbExclamation, "Atenção!!!"
            TxtConta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub ListaConta_DblClick()
    '****************************************************************************************************************************
    SQL = " DELETE ContDctf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(Left(ListaConta.List(ListaConta.ListIndex), 13)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispConta
End Sub
Private Sub CmdContaAdd_Click()
    '****************************************************************************************************************************
    SQL = " DELETE ContDctf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContDctf (Empresa,Classificacao) VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispConta
    '****************************************************************************************************************************
    TxtConta.SetFocus
End Sub
Private Sub DispConta()
    ListaConta.Clear
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContDctf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons("Classificacao")) + Chr(13)
            SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblConsConta = AbreTabela.SqlSELECT(SQL)
            Ms = TblConsConta("Classificacao") + " " + TblConsConta("Descricao")
            Set TblConsConta = Nothing
            ListaConta.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    TxtConta = ""
    LblContaDescricao = ""
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    Demonstrativo
    Screen.MousePointer = 0
End Sub
Private Sub Demonstrativo()
    Dim Dats As String
    Dim DatMes As String
    '****************************************************************************************************************************
    If OptTrim(0).Value = True Then Dats = "'01XX' , '02XX' , '03XX' , '04XX' , '05XX' , '06XX' , '07XX' , '08XX' , '09XX' , '10XX' , '11XX' , '12XX'"
    If OptTrim(1).Value = True Then Dats = "'01XX' , '02XX' , '03XX'"
    If OptTrim(2).Value = True Then Dats = "'04XX' , '05XX' , '06XX'"
    If OptTrim(3).Value = True Then Dats = "'07XX' , '08XX' , '09XX'"
    If OptTrim(4).Value = True Then Dats = "'10XX' , '11XX' , '12XX'"
    '****************************************************************************************************************************
    DatMes = Replace(Dats, "XX", "/" + Format(TblWorkEmp("Data"), "YY"))
    Dats = Replace(Dats, "XX", Format(TblWorkEmp("Data"), "YY"))
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
     '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " DataBase      DATE          ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(200) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("MESES : " + Replace(DatMes, "'", "")) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Zerando a Tabela ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM ContPlano WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + PLstSel("A", ListaConta, 13, "L", False, "Classificacao") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Lançamentos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " 0 AS Anterior, " + Chr(13)
    SQL = SQL + " 0 AS Debito, " + Chr(13)
    SQL = SQL + " 0 AS Credito, " + Chr(13)
    SQL = SQL + " 0 AS Saldo " + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Debitos ..."
    '****************************************************************************************************************************
    SQL = " SELECT Debite,SUM(Valor) AS Valor " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MMRR') IN (" + Dats + ")" + Chr(13)
    SQL = SQL + " AND   Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " AND   Debite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)" + Chr(13)
    SQL = SQL + " GROUP BY Debite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Debite = TblCons("Debite")
            Valor = TblCons("Valor")
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
            SQL = SQL + " Debito = Debito + " + MSqlNum(Valor) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Creditos ..."
    '****************************************************************************************************************************
    SQL = " SELECT Credite,SUM(Valor) AS Valor " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MMRR') IN (" + Dats + ")" + Chr(13)
    SQL = SQL + " AND   Lote <> " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " AND   Credite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel)" + Chr(13)
    SQL = SQL + " GROUP BY Credite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Credite = TblCons("Credite")
            Valor = TblCons("Valor")
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
            SQL = SQL + " Credito = Credito + " + MSqlNum(Valor) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Anterior ..."
    '****************************************************************************************************************************
    SQL = " SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel"
    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSdo.EOF) Then
        TblConsSdo.MoveFirst
        While Not (TblConsSdo.EOF)
            SQL = " SELECT SaldoInicial FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + Left(Replace(Dats, "XX", Right(TblWorkEmp("Data"), 2)), 6) + Chr(13)
            SQL = SQL + " AND   Redutor  = " + MSqlStr(TblConsSdo("Redutor")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                '****************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
                SQL = SQL + " Anterior = " + MSqlNum(TblCons("SaldoInicial")) + Chr(13)
                SQL = SQL + " WHERE Redutor  = " + MSqlStr(TblConsSdo("Redutor")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            TblConsSdo.MoveNext
        Wend
    End If
    Set TblConsSdo = Nothing
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Atual ..."
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel SET " + Chr(13)
    SQL = SQL + " Saldo = Anterior - Debito + Credito "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "ContDctf.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContDctf.rpt") Then Sql_ContDctf
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_ContDctf()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Anterior," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Debito," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Credito," + Chr(13)
    SQL = SQL + "     ContPlanoSaldoRel.Saldo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoSaldoRel ContPlanoSaldoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Redutor = ContPlanoSaldoRel.Redutor" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.GrupoGeral = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao ASC" + Chr(13)
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub


