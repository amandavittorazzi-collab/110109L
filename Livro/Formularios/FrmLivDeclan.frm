VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmLivDeclan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Declan-Ipm(Declaração Anual para o Indice de Participação dos Municípios)"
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
   Icon            =   "FrmLivDeclan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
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
      Begin VB.Frame FraData 
         Height          =   960
         Left            =   100
         TabIndex        =   5
         Top             =   4000
         Width           =   4400
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   7
            Top             =   400
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   6
            Top             =   400
            Width           =   1100
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2500
            TabIndex        =   9
            Top             =   400
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   100
            TabIndex        =   8
            Top             =   400
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivDeclan.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivDeclan.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5880
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2190
         Top             =   5910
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3570
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   240
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6297
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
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
            Height          =   3030
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   4035
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   5200
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivDeclan.frx":091E
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.Label LblTit 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DECLAN IPM"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   3435
         Left            =   4890
         TabIndex        =   11
         Top             =   360
         Width           =   6300
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Data:"
      Height          =   195
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   390
   End
End
Attribute VB_Name = "FrmLivDeclan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Titulo As String
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    TxtDataMin = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
    TxtDataMax = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    If ArquivExiste(Arq) = True Then Kill Arq
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Rel = Left("Declan" + Space(40), 40) + "LinDeclanRes.RPT"
        Print #1, Rel
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    If TxtDataMin = "" Or Val(TxtDataMin) = 0 Then
        TxtDataMin = CStr(TblWorkEmp("DataMin"))
    End If
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        Set Foco = Me.TxtDataMin
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMax_GotFocus()
    If TxtDataMax = "" Or Val(TxtDataMax) = 0 Then
        TxtDataMax = CStr(TblWorkEmp("DataMax"))
    End If
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        Set Foco = Me.TxtDataMax
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Emp = ""
    SQL = " SELECT Associacao" + Chr(13)
    SQL = SQL + " FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + " WHERE SISTEMA = 'LIVROS'" + Chr(13)
    SQL = SQL + " AND Empresa IN(SELECT Empresa FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + "                 WHERE SISTEMA = 'LIVROS'" + Chr(13)
    SQL = SQL + "                 AND   Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                )"
    Set TblCons = AbreTabela.SqlSELECT(SQL): Termometro.Value = Termometro.Value + 1
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Emp <> "" Then
               Emp = Emp + "," + MSqlStr(TblCons("Associacao"))
            Else
               Emp = Emp + "(" + MSqlStr(TblCons("Associacao"))
            End If
            TblCons.MoveNext
        Wend
        Emp = Emp + ")"
    End If
    Set TblCons = Nothing
    If MNull(Emp) = "" Then
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        Ms = "NÃO ESTÁ ASSOSSOCIADO" + Chr(13)
        Ms = Ms + "AS EMPRESAS AO SISTEMA" + Chr(13)
        Ms = Ms + "LIVROS ..." + Chr(13) + Chr(13) + Chr(13)
        Ms = Ms + "ENTRE NO CADASTRO DE" + Chr(13)
        Ms = Ms + "EMPRESA A FAÇA AS" + Chr(13)
        Ms = Ms + "ASSOCIAÇÕES OBRIGATÓRIAS" + Chr(13)
        MsgBox Ms, vbCritical, "ATENÇÃO !!!"
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = 70
    Termometro.Visible = True
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    DeclanRes
    DeclanRecBruta
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LinDeclanRes.rpt") Then Sql_LinDeclanRes
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
'    If UCase(Rpt) = UCase("LinDeclanRes.rpt") Then
'       '*************************************************************************************************************************
'       RptSub = "LinDeclanResTot.rpt"
'       Imprimir.SubreportToChange = RptSub
'       If UCase(RptSub) = UCase("LinDeclanResTotSub.rpt") Then Sql_LinDeclanRes_LinDeclanResTot
'       Imprimir.SQLQuery = SQL
'       Imprimir.SubreportToChange = ""
'       '*************************************************************************************************************************
'    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LinDeclanRes()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Especie," + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Tipo," + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Descricao," + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Valor," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivDeClanresRel LivDeClanresRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivDeClanresRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivDeClanresRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Especie ASC," + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Tipo ASC," + Chr(13)
    SQL = SQL + "     LivDeClanresRel.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_LinDeclanRes_LinDeclanResTot()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " LIVDECLANRECREL.DESCRICAO," + Chr(13)
    SQL = SQL + " LIVDECLANRECREL.RECBRUTA," + Chr(13)
    SQL = SQL + " LIVDECLANRECREL.RECBRUTATOTAL" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LIVDECLANRECREL LIVDECLANRECREL" + Chr(13)
End Sub
Private Sub DeclanRes()
    Me.Caption = "Criando Tabela Auxiliar..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDeclanResRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " Especie                 VARCHAR2(255)  ," + Chr(13)
    SQL = SQL + " Tipo                    VARCHAR2(255)  ," + Chr(13)
    SQL = SQL + " Descricao               VARCHAR2(255)  ," + Chr(13)
    SQL = SQL + " Valor                   NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_LivDeclanResRel ON " + "T" + UsuarioCodigo + "_LivDeclanResRel (Empresa,Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Estado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '1'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Outro Estado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '2'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-Exterior") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '3'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Estado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '5'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Outro Estado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '6'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saidas-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-RESUMO GERAL DAS OPERAÇÕES E PRESTAÇÕES") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas no ano-base") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-Exterior") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Cfop,1,1) = '7'"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-ATIVO IMOBILIZADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Operações relativas ao ativo imobilizado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1406','2406','1551','2551','3551','1552','2552','1553','2553','3553','1554','2554','1555','2555')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-USO OU CONSUMO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Operações relativas ao uso ou consumo") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1407','2407','1556','2556','3556','1557','2557','1253','2253','1303','2303')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-IPI..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-IPI nas entradas de matéria prima") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-OUTRAS OPERAÇÕES COM BASE DE CALCULO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("4-Operações/prestações que não são FG do ICMS ou não utilizadas no VA com base de Calculo") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1949','2949','3949','1126','2126','3126','1154','2154','1414','2414','1415','2415','1904','2904','1505','1506','2505','2506','1601','1602','1604','1605','1663','1664','2663','2664','1901','1902','1903','2901','2902','2903','1905','1906','1907','1908','1909','2905','2906','2907','2908','2909','1912','1913','1914','1915','1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','2912','2913','2914','2915','2916','2917','2918','2919','2920','2921','2922','2923','2924','2925','1926','1933','2933','3930')" + Chr(13)
    SQL = SQL + " AND    NVL(BaseCalculoIcms,0) > 0"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
   '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-OUTRAS OPERAÇÕES SEM BASE DE CALCULO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("5-Operações/prestações que não são FG do ICMS ou não utilizadas no VA Geral") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1949','2949','3949','1126','2126','3126','1154','2154','1414','2414','1415','2415','1904','2904','1505','1506','2505','2506','1601','1602','1604','1605','1663','1664','2663','2664','1901','1902','1903','2901','2902','2903','1905','1906','1907','1908','1909','2905','2906','2907','2908','2909','1912','1913','1914','1915','1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','2912','2913','2914','2915','2916','2917','2918','2919','2920','2921','2922','2923','2924','2925','1926','1933','2933','3930')" + Chr(13)
'   SQL = SQL + " AND    NVL(BaseCalculoIcms,0) = 0"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
   '****************************************************************************************************************************
    Me.Caption = "Totalizando Entradas-ICMS Retido por Substituição Tributária..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Entradas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("6-ICMS Retido por Substituição Tributária") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IcmsSt,0)),0) AS IcmsSt" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1603','2603')"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-ATIVO IMOBILIZADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Operações relativas ao ativo imobilizado") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5412','6412','5551','6551','7551','5552','6552','5553','6553','7553','5554','5555','1555','2555')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-USO OU CONSUMO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Operações ao uso ou consumo") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5413','6413','5556','6556','7556','5557','6557')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-IPI NÃO INTEGRANTE AO ICMS..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-IPI que não integra a base de cálculo de ICMS") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-IPI INTEGRANTE AO ICMS..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("4-IPI que integra a base de cálculo de ICMS") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-OUTRAS OPERAÇÕES..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("5-Operações/prestações que não são FG do ICMS ou não utilizadas no VA de mercadorias com base de Calculo") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5949','6949','7949','5210','6210','7210','5414','6414','5415','6415','5657','6657','5904','6904','5504','5505','6504','6505','5601','5602','5605','5606','5663','5664','5665','5666','6663','6664','6665','6666','5901','5902','5903','6901','6902','6903','5905','5906','5907','5908','5909','6905','6906','6907','6908','6909','5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923','5924','5925','6912','6913','6914','6915','6916','6917','6918','6919','6920','6921','6922','6923','6924','6925','5926','5929','6929','5933','6933','7930')" + Chr(13)
    SQL = SQL + " AND    NVL(BaseCalculoIcms,0) > 0"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-OUTRAS OPERAÇÕES..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("6-Operações/prestações que não são FG do ICMS ou não utilizadas no VA de mercadorias Geral") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5949','6949','7949','5210','6210','7210','5414','6414','5415','6415','5657','6657','5904','6904','5504','5505','6504','6505','5601','5602','5605','5606','5663','5664','5665','5666','6663','6664','6665','6666','5901','5902','5903','6901','6902','6903','5905','5906','5907','5908','5909','6905','6906','6907','6908','6909','5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923','5924','5925','6912','6913','6914','6915','6916','6917','6918','6919','6920','6921','6922','6923','6924','6925','5926','5929','6929','5933','6933','7930')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Saídas-ICMS Retido por Substituição Tributária..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Saidas") + " ," + Chr(13)
    SQL = SQL + MSqlStr("7-ICMS Retido por Substituição Tributária") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IcmsSt,0)),0) AS IcmsSt" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5603','6603')"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Estoques-ESTOQUE INICIAL..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-Estoque") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Estoque Inicial") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Estoques-ESTOQUE FINAL..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-Estoque") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-Estoque Final") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras Informações de Ajuste..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-AJUSTES DO VALOR ADICIONADO E OUTRAS INFORMAÇÕES ECONÔMICO-FISCAIS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("4-Outras Informações de Ajuste") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-Importações destinadas à industrialização ou comercialização") + " ," + Chr(13)
    SQL = SQL + " 0 AS Valor" + Chr(13)
    SQL = SQL + " FROM dual" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Private Sub DeclanRecBruta()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela Auxiliar RECEITA BRUTA..."
   '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDeclanRecRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDeclanRecRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " Descricao               VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " RecBruta                NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " RecBrutaTotal           NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX LivDeclanRecRel ON " + "T" + UsuarioCodigo + "_LivDeclanResRel (Empresa,EntSai,Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Emp = ""
    SQL = " SELECT Associacao" + Chr(13)
    SQL = SQL + " FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + " WHERE SISTEMA = 'LIVROS'" + Chr(13)
    SQL = SQL + " AND Empresa IN(SELECT Empresa FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + "                 WHERE SISTEMA = 'LIVROS'" + Chr(13)
    SQL = SQL + "                 AND   Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                )"
    Set TblCons = AbreTabela.SqlSELECT(SQL): Termometro.Value = Termometro.Value + 1
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Emp <> "" Then
               Emp = Emp + "," + MSqlStr(TblCons("Associacao"))
            Else
               Emp = Emp + "(" + MSqlStr(TblCons("Associacao"))
            End If
            TblCons.MoveNext
        Wend
        Emp = Emp + ")"
    End If
    Set TblCons = Nothing
    If MNull(Emp) = "" Then
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        Ms = "NÃO ESTÁ ASSOSSOCIADO" + Chr(13)
        Ms = Ms + "AS EMPRESAS AO SISTEMA" + Chr(13)
        Ms = Ms + "LIVROS ..." + Chr(13) + Chr(13) + Chr(13)
        Ms = Ms + "ENTRE NO CADASTRO DE" + Chr(13)
        Ms = Ms + "EMPRESA A FAÇA AS" + Chr(13)
        Ms = Ms + "ASSOCIAÇÕES OBRIGATÓRIAS" + Chr(13)
        MsgBox Ms, vbCritical, "ATENÇÃO !!!"
        '************************************************************************************************************************
        Exit Sub
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    MesAnoBase = MDataAtu(TxtDataMin)
    '****************************************************************************************************************************
    While (MDataInv(MesAnoBase) <= MDataInv(MDataAtu(TxtDataMax)))
        '************************************************************************************************************************
        Me.Caption = "Totalizando Vendas ... MES : " + MesAnoBase
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM LivSaidaApu" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   DataEmissao " + MSqlDatBt(MDataPri(MesAnoBase), MDataUlt(MesAnoBase)) + Chr(13)
        SQL = SQL + " AND   Cfop IN ('5102','5405')"
        Set TblCons = AbreTabela.SqlSELECT(SQL): Termometro.Value = Termometro.Value + 1
        RecBruta = MVal(TblCons("ValorContabil"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM LivSaidaApu" + Chr(13)
        SQL = SQL + " WHERE Empresa IN " + Emp + Chr(13)
        SQL = SQL + " AND   DataEmissao " + MSqlDatBt(MDataPri(MesAnoBase), MDataUlt(MesAnoBase)) + Chr(13)
        SQL = SQL + " AND   Cfop IN ('5102','5405')"
        Set TblCons = AbreTabela.SqlSELECT(SQL): Termometro.Value = Termometro.Value + 1
        RecBrutaTotal = MVal(TblCons("ValorContabil"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDeclanRecRel" + Chr(13)
        SQL = SQL + "("
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " DataInicial," + Chr(13)
        SQL = SQL + " DataFinal," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " RecBruta," + Chr(13)
        SQL = SQL + " RecBrutaTotal" + Chr(13)
        SQL = SQL + ") VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
        SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
        SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
        SQL = SQL + MSqlStr(Left(MesAnoBase, 2) + "/20" + Right(MesAnoBase, 2)) + " ," + Chr(13)
        SQL = SQL + MSqlNum(RecBruta) + " ," + Chr(13)
        SQL = SQL + MSqlNum(RecBrutaTotal) + " )"
        AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
        '************************************************************************************************************************
        MesAnoBase = MDataPrx(MesAnoBase)
        '************************************************************************************************************************
    Wend
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
