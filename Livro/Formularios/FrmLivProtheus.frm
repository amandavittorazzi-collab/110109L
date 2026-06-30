VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivProtheus 
   Caption         =   "Integração do Protheus"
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
   Icon            =   "FrmLivProtheus.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20197
      _ExtentY        =   11465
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
      Begin VBUProgressBarControl.VBUProgress Termometro3 
         Height          =   75
         Left            =   3830
         Top             =   4800
         Visible         =   0   'False
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   132
         BackColor       =   8388608
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   9329482
         Picture         =   "FrmLivProtheus.frx":08CA
         FillStyle       =   1
         BorderStyle     =   0
         Value           =   50
      End
      Begin VBUProgressBarControl.VBUProgress Termometro2 
         Height          =   270
         Left            =   2995
         Top             =   4710
         Visible         =   0   'False
         Width           =   5265
         _ExtentX        =   9287
         _ExtentY        =   476
         BackColor       =   9329482
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   12420211
         Picture         =   "FrmLivProtheus.frx":08E6
         FillStyle       =   1
         BorderStyle     =   0
         Value           =   50
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   1950
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   2900
         Width           =   8600
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   10700
         TabIndex        =   9
         Top             =   2900
         Width           =   385
      End
      Begin VB.TextBox TxtDataInicio 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1080
         MaxLength       =   10
         TabIndex        =   3
         Top             =   3570
         Width           =   1200
      End
      Begin VB.TextBox TxtDataTermino 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2640
         MaxLength       =   10
         TabIndex        =   5
         Top             =   3570
         Width           =   1200
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   900
         Left            =   5670
         TabIndex        =   8
         ToolTipText     =   "Verificar Inconsistência nas Movimentações"
         Top             =   5200
         Width           =   5505
         _Version        =   65536
         _ExtentX        =   9710
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Outline         =   0   'False
         Picture         =   "FrmLivProtheus.frx":0902
      End
      Begin Threed.SSCommand CmdGerar 
         Height          =   900
         Left            =   150
         TabIndex        =   7
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5200
         Width           =   5505
         _Version        =   65536
         _ExtentX        =   9710
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Gerar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Outline         =   0   'False
         Picture         =   "FrmLivProtheus.frx":11DC
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   500
         Left            =   150
         Top             =   4600
         Visible         =   0   'False
         Width           =   11000
         _ExtentX        =   19394
         _ExtentY        =   873
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   12420211
         Picture         =   "FrmLivProtheus.frx":1AB6
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   150
         TabIndex        =   11
         Top             =   2900
         Width           =   1545
      End
      Begin VB.Label LblMns 
         Alignment       =   2  'Center
         BackColor       =   &H00BD8473&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   4080
         TabIndex        =   6
         Top             =   3570
         Width           =   7095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Periodo :"
         Height          =   210
         Left            =   150
         TabIndex        =   2
         Top             =   3600
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   2415
         TabIndex        =   4
         Top             =   3600
         Width           =   120
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2000
         Left            =   9000
         Picture         =   "FrmLivProtheus.frx":1AD2
         Stretch         =   -1  'True
         Top             =   500
         Width           =   2000
      End
      Begin VB.Label LblTit 
         Alignment       =   2  'Center
         Caption         =   "GERADOR DE ARQUIVO DE REMESSA PARA O SISTEMA PROTHEUS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00BD8473&
         Height          =   1020
         Left            =   150
         TabIndex        =   1
         Top             =   800
         Width           =   7860
      End
   End
End
Attribute VB_Name = "FrmLivProtheus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents TblConsLivEmpresa As Recordset
Attribute TblConsLivEmpresa.VB_VarHelpID = -1
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtArquivo = MMsn("F:\PROTHEUS\", 1)
    '****************************************************************************************************************************
    LblMns = "Selecione Período e Local do Arquivo ...": DoEvents
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
End Sub
Private Sub TxtArquivo_Change()
    TxtArquivo = MMsn(Left(TxtArquivo, Len(TxtArquivo) - Len(MRight(TxtArquivo, "\"))) + "Protheus" + TblWorkEmp("Empresa") + "_" + Format(TblWorkEmp("Data"), "MMYY"), 1) + ".txt"
End Sub
Private Sub TxtDataInicio_GotFocus()
    If TxtEmpresa <> "" And (TxtDataInicio = "" Or Val(TxtDataInicio) = 0) Then
        TxtDataInicio = CStr(TblWorkEmp("Data"))
    End If
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataInicio_LostFocus()
    TxtDataInicio.BackColor = &H80000005
    If Len(TxtDataInicio) <> 0 Then
        Set Foco = Me.TxtDataInicio
        TxtDataInicio = MFormat(TxtDataInicio, "##/##/####")
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = CStr(TblWorkEmp("Data"))
    End If
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataTermino_LostFocus()
    TxtDataTermino.BackColor = &H80000005
    If Len(TxtDataTermino) <> 0 Then
        Set Foco = Me.TxtDataTermino
        TxtDataTermino = MFormat(TxtDataTermino, "##/##/####")
    End If
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtArquivo
    FrmCaminho.Show
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub CmdGerar_Click()
    '****************************************************************************************************************************
    Open TxtArquivo For Output As #1
    '****************************************************************************************************************************
    '****************************************** TESTE ***************************************************************************
    '****************************************************************************************************************************
    'T078
    'T080
    'T013GEMS
    'T906
    '****************************************************************************************************************************
    T001                                       'Identificação da Empresa
    T001AD                                     'Equipamentos Ecf/Sat
    T002                                       'Dados COntabilista
    T003                                       'Partcipantes
    T005                                       'Unidades de Produtos
    T006                                       'Unidades de Integração-Conversora
    T006AA                                     'Unidades de Integração-Fatores
    T007                                       'Produtos
    T009                                       'Tipo Movimento
    T011                                       'Centro de Custo
    T013GEMS 'T013AI/T013AJ/T013AP/T015/T015AE 'Notas Gems
    T013PED  'T013AI/T013AJ/T013AP/T015/T015AE 'Notas Pedidos
    T078     'T078AA/T078AB/T078AC/T078AD      'Ecf
    T080     'T080AA/T080AB/T080AC/T903/T903AA 'Sat
   'T906     'T906AA/T906AB/T906AC             'Ecf
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    DispTxt                                    'NotPad
    '****************************************************************************************************************************
End Sub
Private Sub T001()
    '****************************************************************************************************************************
    LblMns = "T001 - Identificação da Empresa ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "T001"; "|";                                                                                                       '01-Tipo
    Print #1, TblWorkEmp("Empresa"); "|";                                                                                        '02-Empresa
    Print #1, "|";                                                                                                               '03-
    Print #1, "|"                                                                                                                '04-
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T001AD()
    '****************************************************************************************************************************
    LblMns = "T001AD - Equipamentos Ecf/Sat...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * " + Chr(13)
    SQL = SQL + " FROM LivEcf" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Ecf) IN (SELECT Empresa,Ecf" + Chr(13)
    SQL = SQL + "                         FROM VendaEcf" + Chr(13)
    SQL = SQL + "                         WHERE  Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                         AND    Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        )" + Chr(13)
    SQL = SQL + " ORDER BY Ecf"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT001AD = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT001AD.EOF) Then
        '************************************************************************************************************************
        TblConsT001AD.MoveFirst
        While Not (TblConsT001AD.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T001AD"; "|";                                                                                               '01-Tipo
            Print #1, Trim(TblConsT001AD("Ecf")); "|";                                                                             '02-Codigo
            Print #1, Trim(MChrDos(TblConsT001AD("Modelo"))); "|";                                                                 '03-Modelo
            Print #1, Trim(MChrDos(TblConsT001AD("Serial"))); "|";                                                                 '04-Serie
            Print #1, Trim(TblConsT001AD("Ecf")); "|";                                                                             '05-Num.Pdv
            Print #1, "|"                                                                                                          '06-Taf
            '********************************************************************************************************************
            TblConsT001AD.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsT001AD = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T002()
    '****************************************************************************************************************************
    LblMns = "T002 - Dados Contabilista ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsT002 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT002.EOF) Then
        SQL = "SELECT C.Uf,M.Codigo" + Chr(13)
        SQL = SQL + " FROM CadMunicipio M," + Chr(13)
        SQL = SQL + "      Cep C" + Chr(13)
        SQL = SQL + " WHERE C.Uf = M.Uf" + Chr(13)
        SQL = SQL + " AND   C.Nome = C.Nome" + Chr(13)
        SQL = SQL + " AND   C.Codigo = " + MSqlStr(TblConsT002("Cep"))
        Set TblConsMun = AbreTabela.SqlSELECT(SQL)
        Print #1, "|";
        Print #1, "T002"; "|";                                                                                                   '01 TIPO
        If Len(Trim(MNull(TblConsT002("CnpjCpf")))) = 11 Then
            Print #1, "1"; "|";                                                                                                  '02 TIPO CONTABILISTA
            Cpf = MFormat(TblConsT002("CnpjCpf"), "{###.###.###-##}")
            Cnpj = ""
        Else
            Print #1, "2"; "|";
            Cpf = ""
            Cnpj = MFormat(TblConsT002("CnpjCpf"), "{##.###.###/####-##}")
        End If
                '1 FISICO
                '2 JURIDICO
        Print #1, TblConsT002("Contabilista"); "|";                                                                              '03 NOME
        Print #1, Cpf; "|";                                                                                                      '04 CPF
        Print #1, TblConsT002("Crc"); "|";                                                                                       '05 CRC
        Print #1, Cnpj; "|";                                                                                                     '06 CNPJ
        Print #1, TblConsT002("Cep"); "|";                                                                                       '07 CEP
        Print #1, MLeft(TblConsT002("Endereco"), " "); "|";                                                                      '08 TIPO LOGRADOURO
        Print #1, TblConsT002("Endereco"); "|";                                                                                  '09 ENDEREÇO
        Print #1, TblConsT002("Numero"); "|";                                                                                    '10 NUMERO
        Print #1, TblConsT002("Complemento"); "|";                                                                               '11 COMPLEMENTO ENDEREÇO
        Print #1, MLeft(TblConsT002("Bairro"), " "); "|";                                                                        '12 TIPO BAIRRO
        Print #1, TblConsT002("Bairro"); "|";                                                                                    '13 BAIRRO
        Print #1, "|";                                                                                                           '14 DDD
        Print #1, TblConsT002("Fone"); "|";                                                                                      '15 FONE
        Print #1, "|";                                                                                                           '16 DDD FAX
        Print #1, TblConsT002("Fax"); "|";                                                                                       '17 FAX
        Print #1, TblConsT002("Email"); "|";                                                                                     '18 EMAIL
        Print #1, TblConsMun("Uf"); "|";                                                                                         '19 UF
        Print #1, TblConsMun("Codigo"); "|";                                                                                     '20 CODIGO MUNICIPIO
        Print #1, TblConsT002("Qualificacao"); "|"                                                                               '21 QUALIFICACAO
        '************************************************************************************************************************
        Set TblConsMun = Nothing
        '************************************************************************************************************************
        Set TblConsT002 = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T003()
    '****************************************************************************************************************************
    LblMns = "T003 - Participantes ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ("
    SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.Razao AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor V, CEP C" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = V.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04','05')" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.NomeFat AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais   AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM VendaPedido P, CadDestinatario V, Cep C" + Chr(13)
    SQL = SQL + " WHERE P.Destinatario = V.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + " AND   P.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   P.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   P.SituacaoDocFiscal NOT IN (2,4)" + Chr(13)
    SQL = SQL + " AND   P.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   P.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   NOT EXISTS" + Chr(13)
    SQL = SQL + "        ( SELECT 1" + Chr(13)
    SQL = SQL + "           FROM  EstGems X" + Chr(13)
    SQL = SQL + "           WHERE X.DocumentoEmitente = V.Codigo" + Chr(13)
    SQL = SQL + "           AND   X.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "           AND   X.TipoGems IN ('1','2') AND X.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "           AND   X.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "           AND   X.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "           AND   X.SituacaoDocFiscal = '00'" + Chr(13)
    SQL = SQL + "               AND   X.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "           AND   X.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.Razao AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais   AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM CccOperadora G, CadFornecedor V, Cep C" + Chr(13)
    SQL = SQL + " WHERE G.Fornecedor = V.Codigo" + Chr(13)
    SQL = SQL + " AND EXISTS ( SELECT 1 FROM CccCartao X WHERE X.Operadora = G.Codigo " + Chr(13)
    SQL = SQL + " AND   X.Emissao BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   X.Loja = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.Razao AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor V, Cep C,LivCadEmpresa E,CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = V.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   T.LivrosIcms = " + MSqlStr("X") + " AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.Razao AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM LivCodApuracaoVrE113 G,CadFornecedor V, Cep C,LivCadEmpresa E" + Chr(13)
    SQL = SQL + " WHERE G.Participante = V.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " V.Razao AS Nome," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CNPJCPF,'.',''),'-',''),'/',''),0),'00000000000000')) AS CNPJCPF," + Chr(13)
    SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
    SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + " V.Numero AS Numero," + Chr(13)
    SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + " V.CodPais AS Pais," + Chr(13)
    SQL = SQL + " V.Cep AS Cep," + Chr(13)
    SQL = SQL + " C.Nome AS Cidade," + Chr(13)
    SQL = SQL + " C.UF AS UF" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor V, Cep C,LivCadEmpresa E,CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = V.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    If Not IsNull(TblConsLivEmpresa("GeracaoCiap")) Then
        SQL = SQL + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Razao AS Nome," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
        SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
        SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
        SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
        SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + " V.Numero AS Numero," + Chr(13)
        SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + " V.CodPais AS Pais," + Chr(13)
        SQL = SQL + " V.Cep AS Cep," + Chr(13)
        SQL = SQL + " C.Nome AS Cidade," + Chr(13)
        SQL = SQL + " C.UF AS UF" + Chr(13)
        SQL = SQL + " FROM LivCiapCaf L,LivCiapComponente G,CadFornecedor V, Cep C" + Chr(13)
        SQL = SQL + " WHERE G.Fornecedor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   L.Registro = G.Registro" + Chr(13)
        SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.DataEntrada BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   L.Registro IN (SELECT Registro FROM LivCiapMov " + Chr(13)
        SQL = SQL + "                    WHERE Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'CI'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'IM'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Razao AS Nome," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
        SQL = SQL + " NVL(V.FisJur,'J') AS FisJur," + Chr(13)
        SQL = SQL + " DECODE(V.IeRg,'Isento','',V.IeRg) AS IeRg," + Chr(13)
        SQL = SQL + " REPLACE(V.CodMunicipio,'-','') AS CodigoMunicipio," + Chr(13)
        SQL = SQL + " V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + " V.Numero AS Numero," + Chr(13)
        SQL = SQL + " V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + " V.CodPais AS Pais," + Chr(13)
        SQL = SQL + " V.Cep AS Cep," + Chr(13)
        SQL = SQL + " C.Nome AS Cidade," + Chr(13)
        SQL = SQL + " C.UF AS UF" + Chr(13)
        SQL = SQL + " FROM LivCiapCaf L,LivCiapComponente G,CadFornecedor V, Cep C" + Chr(13)
        SQL = SQL + " WHERE G.Fornecedor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   L.Registro = G.Registro" + Chr(13)
        SQL = SQL + " AND   V.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Sequencia = '0000000000'" + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   L.Registro IN (SELECT Registro FROM LivCiapMov " + Chr(13)
        SQL = SQL + "                    WHERE  Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                    AND    Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'CI'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'IM'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    End If
    SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE V.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT003 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT003.EOF) Then
        '****************************************************************************************************************************
        TblConsT003.MoveFirst
        While Not (TblConsT003.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T003"; "|";                                                                                               '01-Tipo
            Print #1, Trim(TblConsT003("Referencia")); "|";                                                                      '02-Codigo
            Print #1, Trim(MChrDos(MNull(TblConsT003("Nome")))); "|";                                                            '03-Nome
            Pais = TblConsT003("Pais")
            Print #1, PFormat(Pais, "#####"); "|";                                                                               '04-Pais
            If MVal(Pais) <> 1058 Then
               Print #1, "|";                                                                                                    '05-Cnpj
               Print #1, "|";                                                                                                    '06-Cpf
               Print #1, "|";                                                                                                    '07-Ie
               Print #1, "|";                                                                                                    '08-Cod.Municipio
               Print #1, "|";                                                                                                    '09-Suframa
            Else
                If TblConsT003("FisJur") = "J" Then
                    Print #1, MFormat(TblConsT003("CnpjCpf"), "{##.###.###/####-##}"); "|";
                    Print #1, "|";
                Else
                    Print #1, "|";
                    Print #1, MFormat(TblConsT003("CnpjCpf"), "{###.###.###-##}"); "|";
                End If
                Print #1, MLimpaCpo(MNull(TblConsT003("IeRg")), , True, , "D"); "|";
                Print #1, MNull(TblConsT003("CodigoMunicipio")); "|";
                Print #1, "|";
            End If
            Print #1, "|";                                                                                                       '10-TipoLogradouro
            Print #1, MNull(TblConsT003("Endereco")); "|";                                                                       '11-Endereço
            Print #1, MNull(TblConsT003("Numero")); "|";                                                                         '12-Numero
            Print #1, "|";                                                                                                       '13-Complemento
            Print #1, "|";                                                                                                       '14-Tipo de Bairro
            Print #1, MNull(TblConsT003("Bairro")); "|";                                                                         '15-Bairro
            Print #1, TblConsT003("UF"); "|";                                                                                    '16-Uf
            Print #1, TblConsT003("Cep"); "|";                                                                                   '17-Cep
            Print #1, "|";                                                                                                       '18-DDD
            Print #1, "|";                                                                                                       '19-Fone
            Print #1, "|";                                                                                                       '20-DDD
            Print #1, "|";                                                                                                       '21-Fax
            Print #1, "|";                                                                                                       '22-Email
            Print #1, Format("01/01/" + Right(TblWorkEmp("Data"), 4), "YYYYMMDD"); "|";                                          '23-Cadastro
            If TblConsT003("FisJur") = "F" Then
               Print #1, "1"; "|"                                                                                                '24-Tipo
            Else
               Print #1, "2"; "|"
            End If
            '********************************************************************************************************************
            TblConsT003.MoveNext
        Wend
    End If
    Set TblConsT003 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub

Private Sub T005()
    '****************************************************************************************************************************
    LblMns = "T005 - Unidades Produtos...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Unidade" + Chr(13)
    SQL = SQL + " FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT I.Produto FROM EstGems G,EstGemsItem I, cadTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "                  AND    G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    NOT ((NVL(G.ProprioTerceiros,'T') = 'P' AND G.DocumentoEspecie = 'FE')" + Chr(13)
    SQL = SQL + "                  OR     G.ImportacaoNumero IS NOT NULL AND (G.Importacao = '0' OR G.Importacao = '1'))" + Chr(13)
    SQL = SQL + "                  AND    T.Codigo = G.TipoMovimento" + Chr(13)
    SQL = SQL + "                  AND    T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Transporte IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.LIVROSICMS = 'X' " + Chr(13)
    SQL = SQL + "                  AND    G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto FROM VendaPedido P,VendaPedidoItem I, CADTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    T.Codigo = P.TipoMovimento" + Chr(13)
    SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    T.LIVROSICMS = 'X'" + Chr(13)
    SQL = SQL + "                  AND    P.EntSai = 'S'" + Chr(13)
    SQL = SQL + "                  AND    P.ChaveNfe IS NULL" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto FROM VendaEcf P,VendaEcfItem I" + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    P.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto FROM VendaEcf P,VendaEcfProd I" + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    P.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.ValorContabil > 0" + Chr(13)
    SQL = SQL + "                  AND    P.Registro NOT IN (" + Chr(13)
    SQL = SQL + "                                            SELECT Registro" + Chr(13)
    SQL = SQL + "                                            FROM  VendaEcfCupomNfce" + Chr(13)
    SQL = SQL + "                                           )" + Chr(13)
    '****************************************************************************************************************************
    DataCat44 = MDataUlt(MDataAnt(MDataUlt(MDataAnt(TblWorkEmp("Data")))))
    '****************************************************************************************************************************
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT Codigo FROM LivCat44" + Chr(13)
    SQL = SQL + "                  WHERE Empresa IN (SELECT Associacao FROM CadEmpresaGrupo " + Chr(13)
    SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                    AND Sistema = 'ESTOQUE' " + Chr(13)
    SQL = SQL + "                                    ) " + Chr(13)
    SQL = SQL + "                  AND   Data BETWEEN " + MsqlDat(DataCat44) + " AND  " + MsqlDat(CDate(DataCat44) + 1) + Chr(13)
    SQL = SQL + "                  AND   Estoque > 0" + Chr(13)
    SQL = SQL + "                  AND   PuueTotal > 0" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto "
    SQL = SQL + "                  FROM LivEstInv P,LivEstInvItem I " + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro " + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.Sped IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    P.SpedMMAA = " + MSqlStr(Format(TxtDataInicio, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND    I.Quantidade > 0 " + Chr(13)
    SQL = SQL + "                  AND    I.Total > 0 " + Chr(13)
    If Not IsNull(TblConsLivEmpresa("GeracaoCiap")) Then
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto FROM  LivCiapMov" + Chr(13)
        SQL = SQL + "                  WHERE Tipo IN ('IM','IA','SI')" + Chr(13)
        SQL = SQL + "                  AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'CI'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'IM'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        If TblConsLivEmpresa("CiapMesAno") <> Format(MDataUlt(TxtDataTermino), "MMYY") Then
            SQL = SQL + "                  AND Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        End If
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto FROM  LivCiapMov" + Chr(13)
        SQL = SQL + "                  WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND    Registro IN (SELECT Registro FROM LivCiapMov " + Chr(13)
        SQL = SQL + "                                      WHERE Tipo IN ('CI')" + Chr(13)
        SQL = SQL + "                                      AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If TblConsLivEmpresa("CiapMesAno") <> Format(MDataUlt(TxtDataTermino), "MMYY") Then
        SQL = SQL + "                                     AND Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        End If
        SQL = SQL + "                                     )" + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'IA'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    End If
    If Not (EmpresaUF = "SP" Or EmpresaUF = "MG" Or EmpresaUF = "RS") Then
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto" + Chr(13)
        SQL = SQL + "                  FROM (" + Chr(13)
        SQL = SQL + "                        SELECT" + Chr(13)
        SQL = SQL + "                        I.Produto" + Chr(13)
        SQL = SQL + "                        FROM " + Chr(13)
        SQL = SQL + "                        Estgems G," + Chr(13)
        SQL = SQL + "                        EstgemsItem I," + Chr(13)
        SQL = SQL + "                        CadProduto P," + Chr(13)
        SQL = SQL + "                        CadTipoMovimento T," + Chr(13)
        SQL = SQL + "                        CadFornecedor F," + Chr(13)
        SQL = SQL + "                        Cep C," + Chr(13)
        SQL = SQL + "                        CadMunicipio M" + Chr(13)
        SQL = SQL + "                        WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                        AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "                        AND   G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                        AND   G.DocumentoEMitente = F.Codigo" + Chr(13)
        SQL = SQL + "                        AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + "                        AND   C.Nome = M.Nome" + Chr(13)
        SQL = SQL + "                        AND   C.Uf = M.Uf" + Chr(13)
        SQL = SQL + "                        AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                        AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND   G.RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + "                        AND   G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "                        AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
        SQL = SQL + "                        AND   G.TipoGems = '1'" + Chr(13)
        SQL = SQL + "                        AND   SUBSTR(G.Cfop,1,1)='1'" + Chr(13)
        SQL = SQL + "                        AND   T.LivrosIcms = 'X'" + Chr(13)
        SQL = SQL + "                        AND   I.Total <> 0" + Chr(13)
        SQL = SQL + "                        AND   F.Tipo = '11'" + Chr(13)
        SQL = SQL + "                        AND   C.UF = " + MSqlStr(EmpresaUF) + Chr(13)
        SQL = SQL + "                        GROUP BY  " + Chr(13)
        SQL = SQL + "                        I.Produto" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
    End If
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND   Unidade IS NOT NULL" + Chr(13)
    SQL = SQL + " GROUP BY Unidade" + Chr(13)
    SQL = SQL + " ORDER BY Unidade"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT005 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT005.EOF) Then
        '************************************************************************************************************************
        TblConsT005.MoveFirst
        While Not (TblConsT005.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT Nome FROM CadProdutoUnidade" + Chr(13)
            SQL = SQL + "  WHERE Codigo = " + MSqlStr(MNull(TblConsT005("Unidade")))
            Set TblConsUnidade = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T005"; "|";                                                                                               '01-Tipo
            Print #1, Trim(TblConsT005("Unidade")); "|";                                                                         '02-Codigo
            Print #1, Trim(MChrDos(MNull(TblConsUnidade("Nome")))); "|";                                                         '03-Nome
            Print #1, "|"                                                                                                        '04-CodigoUnidadeEcf
            '********************************************************************************************************************
            Set TblConsUnidade = Nothing
            '********************************************************************************************************************
            TblConsT005.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsT005 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T006()
    '****************************************************************************************************************************
    LblMns = "T006 - Unidades de Integração-Conversora ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "T006"; "|";                                                                                                       '01-Tipo
    Print #1, "UN"; "|"                                                                                                          '02-Unidade Conversora
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T006AA()
    '****************************************************************************************************************************
    LblMns = "T006AA - Unidades de Integração-Fatores ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "T006AA"; "|";                                                                                                     '01-Tipo
    Print #1, "UN"; "|";                                                                                                         '02-Unidade Conversora
    Print #1, "0,00"; "|"                                                                                                        '02-Fator
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T007()
    '****************************************************************************************************************************
    LblMns = "T007 - Produtos ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT I.Produto FROM EstGems G,EstGemsItem I, CadTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "                  AND    G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    G.SituacaoDocFiscal NOT IN ('05')" + Chr(13)
    SQL = SQL + "                  AND    NOT ((NVL(G.ProprioTerceiros,'T') = 'P' AND G.DocumentoEspecie = 'FE')" + Chr(13)
    SQL = SQL + "                  OR     G.ImportacaoNumero IS NOT NULL AND (G.Importacao = '0' OR G.Importacao = '1'))" + Chr(13)
    SQL = SQL + "                  AND    I.Total >= 0 " + Chr(13)
    SQL = SQL + "                  AND    T.Codigo = G.TipoMovimento" + Chr(13)
    SQL = SQL + "                  AND    T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Transporte IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.LivrosIcms = " + MSqlStr("X") + " AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "                  AND    G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto FROM VendaPedido P,VendaPedidoItem I, CadTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    P.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "                  AND    T.LivrosIcms = 'X'" + Chr(13)
    SQL = SQL + "                  AND    P.EntSai = 'S'" + Chr(13)
    SQL = SQL + "                  AND    P.ChaveNfe IS NULL" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto FROM VendaEcf P,VendaEcfCupomItem I,VendaEcfItem X" + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                  AND    P.Registro = X.Registro" + Chr(13)
    SQL = SQL + "                  AND    P.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    I.Total > " + MSqlNum("0") + Chr(13)
    SQL = SQL + "                  AND    I.Aliquota = X.Icms" + Chr(13)
   'SQL = SQL + "                  AND    I.Quantidade > 0" + Chr(13)
    SQL = SQL + "                  AND    P.Registro NOT IN (" + Chr(13)
    SQL = SQL + "                                            SELECT Registro" + Chr(13)
    SQL = SQL + "                                            FROM  VendaEcfCupomNfce" + Chr(13)
    SQL = SQL + "                                           )" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT I.Produto "
    SQL = SQL + "                  FROM LivEstInv P,LivEstInvItem I " + Chr(13)
    SQL = SQL + "                  WHERE  P.Registro = I.Registro " + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.Sped IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    P.SpedMMAA = " + MSqlStr(Format(TxtDataInicio, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND    I.Quantidade > 0 " + Chr(13)
    SQL = SQL + "                  AND    I.Total > 0 " + Chr(13)
    '****************************************************************************************************************************
    DataCat44 = MDataUlt(MDataAnt(MDataUlt(MDataAnt(TblWorkEmp("Data")))))
    '****************************************************************************************************************************
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT Codigo FROM LivCat44" + Chr(13)
    SQL = SQL + "                  WHERE Empresa IN (SELECT Associacao FROM CadEmpresaGrupo " + Chr(13)
    SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                    AND Sistema = 'ESTOQUE' " + Chr(13)
    SQL = SQL + "                                    ) " + Chr(13)
    SQL = SQL + "                  AND   Data BETWEEN " + MsqlDat(DataCat44) + " AND  " + MsqlDat(CDate(DataCat44) + 1) + Chr(13)
    SQL = SQL + "                  AND   Estoque > 0" + Chr(13)
    SQL = SQL + "                  AND   PuueTotal > 0" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT Item AS Codigo FROM LivCodApuracaoVrE113" + Chr(13)
    SQL = SQL + "                  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND   Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    '****************************************************************************************************************************
    If Not IsNull(TblConsLivEmpresa("GeracaoCiap")) Then
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto FROM  LivCiapMov" + Chr(13)
        SQL = SQL + "                  WHERE Tipo IN ('IM','IA','SI')" + Chr(13)
        SQL = SQL + "                  AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'CI'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov WHERE  Tipo = 'IM'  AND Data < " + MsqlDat(TxtDataInicio) + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + "                  AND   Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto FROM  LivCiapMov" + Chr(13)
        SQL = SQL + "                  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   Registro IN (SELECT Registro FROM LivCiapMov " + Chr(13)
        SQL = SQL + "                                     WHERE Tipo IN ('CI')" + Chr(13)
        SQL = SQL + "                                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                     AND   Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                                    )" + Chr(13)
        SQL = SQL + "                  AND   Registro NOT IN (SELECT Registro FROM LivCiapMov" + Chr(13)
        SQL = SQL + "                                         WHERE Tipo = 'IA'" + Chr(13)
        SQL = SQL + "                                         AND   Data < " + MsqlDat(TxtDataInicio) + Chr(13)
        SQL = SQL + "                                         AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                         )" + Chr(13)
    End If
    If Not (EmpresaUF = "SP" Or EmpresaUF = "MG" Or EmpresaUF = "RS") Then
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT Produto AS Codigo" + Chr(13)
        SQL = SQL + "                  FROM (" + Chr(13)
        SQL = SQL + "                        SELECT" + Chr(13)
        SQL = SQL + "                        I.Produto" + Chr(13)
        SQL = SQL + "                        FROM " + Chr(13)
        SQL = SQL + "                        Estgems G," + Chr(13)
        SQL = SQL + "                        EstgemsItem I," + Chr(13)
        SQL = SQL + "                        CadProduto P," + Chr(13)
        SQL = SQL + "                        CadTipoMovimento T," + Chr(13)
        SQL = SQL + "                        CadFornecedor F," + Chr(13)
        SQL = SQL + "                        Cep C," + Chr(13)
        SQL = SQL + "                        CadMunicipio M" + Chr(13)
        SQL = SQL + "                        WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                        AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "                        AND   G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                        AND   G.DocumentoEMitente = F.Codigo" + Chr(13)
        SQL = SQL + "                        AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + "                        AND   C.Nome = M.Nome" + Chr(13)
        SQL = SQL + "                        AND   C.Uf = M.Uf" + Chr(13)
        SQL = SQL + "                        AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                        AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND   G.RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + "                        AND   G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "                        AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
        SQL = SQL + "                        AND   G.TipoGems = '1'" + Chr(13)
        SQL = SQL + "                        AND   SUBSTR(G.Cfop,1,1)='1'" + Chr(13)
        SQL = SQL + "                        AND   T.LivrosIcms = 'X'" + Chr(13)
        SQL = SQL + "                        AND   I.Total <> 0" + Chr(13)
        SQL = SQL + "                        AND   F.Tipo = '11'" + Chr(13)   ' PRODUTOR RURAL
        SQL = SQL + "                        AND   C.UF = " + MSqlStr(EmpresaUF) + Chr(13) ' SOMENTE DO ESTADO
        SQL = SQL + "                        GROUP BY  "
        SQL = SQL + "                        I.Produto" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
    End If
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND Codigo <> '00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT007 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT007.EOF) Then
        '************************************************************************************************************************
        TblConsT007.MoveFirst
        While Not (TblConsT007.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T007"; "|";                                                                                               '01-Tipo
            Print #1, Trim(TblConsT007("Referencia")); "|";                                                                      '02-Codigo
            Print #1, Trim(MChrDos(MNull(TblConsT007("Nome")))); "|";                                                            '03-Nome
            Print #1, MDecode(TblConsT007("Ean"), "0000000000000", TblConsT007("Ean13"), TblConsT007("Ean")); "|";               '04-Ean
            Print #1, Trim(TblConsT007("Unidade")); "|";                                                                         '05-Unidade
            Print #1, Trim(TblConsT007("Atividade")); "|";                                                                       '06-Atividade
            Print #1, MNull(TblConsT007("Dip")); "|";                                                                            '07-NCM
            Print #1, "|";                                                                                                       '08-Exceção de NCM
            Print #1, Mid(TblConsT007("Dip"), 1, 2); "|";                                                                        '09-Cod_Gen
            Print #1, "|";                                                                                                       '10-Cod_Serviço
            Print #1, "|";                                                                                                       '11-Cod_Combustivel_Anp
            Print #1, "|";                                                                                                       '12-Cod_Bebida_Fabricante
            Print #1, "|";                                                                                                       '13-Cod_Bebida
            Print #1, "0"; "|";                                                                                                  '14-Origem 0-Nacional
            Print #1, Format("01/01/" + Right(TblWorkEmp("Data"), 4), "YYYYMMDD"); "|";                                          '15-Cadastro
            Print #1, Trim(PFormat(TblConsT007("SintegraIcm"), "{99#,##}")); "|";                                                '16-Aliq_Icms
            Print #1, "1"; "|";                                                                                                  '17-Estoque 1-No Estabelecimento
            Print #1, Trim(PFormat(0, "{99#,##}")); "|";                                                                         '18-Aliq_Ipi
            Print #1, Trim(PFormat(0, "{99#,##}")); "|"                                                                          '19-Red_Base_Calc
            '********************************************************************************************************************
            T007AA TblConsT007("Codigo")
            TblConsT007.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsT007 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T007AA(ByVal Produto As String)
    '****************************************************************************************************************************
    LblMns = "T007 - Produtos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT TRUNC(S.Data) As Data,TO_CHAR(S.Data,'HH24:MI:SS') AS Hora,S.DescAnterior,P.Nome AS DescAtual" + Chr(13)
    SQL = SQL + " FROM Sped0205 S," + Chr(13)
    SQL = SQL + "      CadProduto P" + Chr(13)
    SQL = SQL + " WHERE S.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + " AND   S.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   S.Codigo = " + MSqlStr(Produto) + Chr(13)
    SQL = SQL + " AND   S.DescAnterior <>  P.Nome" + Chr(13)
    SQL = SQL + " ORDER BY S.Data"
    '****************************************************************************************************************************
    Set TblConsT007AA = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT007AA.EOF) Then
        '************************************************************************************************************************
        TblConsT007AA.MoveFirst
        While Not (TblConsT007AA.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T007AA"; "|";                                                                                               '01-Tipo
            Print #1, Format(TblConsT007AA("Data"), "YYYYMMDD"); "|";                                                              '02-Data
            Print #1, Trim(MChrDos(TblConsT007AA("DescAtual"))); "|";                                                              '03-DescAtual
            Print #1, Trim(MChrDos(MNull(TblConsT007AA("DescAnterior")))); "|";                                                    '04-DescAnterior
            Print #1, Trim(TblConsT007AA("Hora")); "|"                                                                             '05-Hora.Pdv
            '********************************************************************************************************************
            TblConsT007AA.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsT007AA = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T009()
    '****************************************************************************************************************************
    LblMns = "T009 - Tipo Movimento...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Nome" + Chr(13)
    SQL = SQL + " FROM CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT G.TipoMovimento FROM EstGems G,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "                  AND    G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    NOT ((NVL(G.ProprioTerceiros,'T') = 'P' AND G.DocumentoEspecie = 'FE')" + Chr(13)
    SQL = SQL + "                  OR     G.ImportacaoNumero IS NOT NULL AND (G.Importacao = '0' OR G.Importacao = '1'))" + Chr(13)
    SQL = SQL + "                  AND    T.Codigo = G.TipoMovimento" + Chr(13)
    SQL = SQL + "                  AND    T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.Transporte IS NULL " + Chr(13)
    SQL = SQL + "                  AND    T.LIVROSICMS = 'X' " + Chr(13)
    SQL = SQL + "                  AND    G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT P.TipoMovimento FROM VendaPedido P,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "                  WHERE  T.Codigo = P.TipoMovimento" + Chr(13)
    SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + "                  AND    T.LIVROSICMS = 'X'" + Chr(13)
    SQL = SQL + "                  AND    P.EntSai = 'S'" + Chr(13)
    SQL = SQL + "                  AND    P.ChaveNfe IS NULL" + Chr(13)
    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT P.TipoMovimento FROM VendaEcf P" + Chr(13)
    SQL = SQL + "                  WHERE  P.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT009 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT009.EOF) Then
        '************************************************************************************************************************
        TblConsT009.MoveFirst
        While Not (TblConsT009.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T009"; "|";                                                                                               '01-Tipo
            Print #1, Trim(TblConsT009("Codigo")); "|";                                                                          '02-Codigo
            Print #1, Trim(MChrDos(TblConsT009("Nome"))); "|"                                                                    '03-Nome
            '********************************************************************************************************************
            TblConsT009.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsT009 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T011()
    '****************************************************************************************************************************
    LblMns = "T011 - Centro de Custo ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "T011"; "|";                                                                                                       '01-Tipo
    Print #1, Format("01/01/" + Right(TblWorkEmp("Data"), 4), "YYYYMMDD"); "|";                                                  '02-Cadastro
    Print #1, "00000"; "|";                                                                                                      '03-Código C.Custo
    Print #1, "NÃO DEFINIDO"; "|"                                                                                                '04-Descrição
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T013GEMS()
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Gems ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = ""
    SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       G.Registro," + Chr(13)
    SQL = SQL + "       G.DocumentoEmitente," + Chr(13)
    SQL = SQL + "       G.DocumentoEspecie," + Chr(13)
    SQL = SQL + "       G.DocumentoSerie," + Chr(13)
    SQL = SQL + "       G.Documento," + Chr(13)
    SQL = SQL + "       G.ChaveNfe," + Chr(13)
    SQL = SQL + "       NULL AS Protocolo," + Chr(13)
    SQL = SQL + "       G.ProprioTerceiros," + Chr(13)
    SQL = SQL + "       G.IndPgto," + Chr(13)
    SQL = SQL + "       G.DocumentoData," + Chr(13)
    SQL = SQL + "       G.Data," + Chr(13)
    SQL = SQL + "       G.ValorContabil," + Chr(13)
    SQL = SQL + "       G.Cfop," + Chr(13)
    SQL = SQL + "       NVL(G.Desconto,0) + NVL(G.DescontoProduto,0) AS Desconto," + Chr(13)
    SQL = SQL + "       G.ValorTotal," + Chr(13)
    SQL = SQL + "       G.SegFrete," + Chr(13)
    SQL = SQL + "       G.DespAces," + Chr(13)
    SQL = SQL + "       G.BaseIcms," + Chr(13)
    SQL = SQL + "       G.Icms," + Chr(13)
    SQL = SQL + "       G.IcmsSt," + Chr(13)
    SQL = SQL + "       G.InfComplementar," + Chr(13)
    SQL = SQL + "       G.Ipi," + Chr(13)
    SQL = SQL + "       G.ValorPis," + Chr(13)
    SQL = SQL + "       G.ValorCofins," + Chr(13)
    SQL = SQL + "       G.Observacao, " + Chr(13)
    SQL = SQL + "       G.SituacaoDocFiscal, " + Chr(13)
    SQL = SQL + "       G.Importacao," + Chr(13)
    SQL = SQL + "       G.ImportacaoNumero" + Chr(13)
    SQL = SQL + "       FROM EstGems G, CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       WHERE G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "       AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "       AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "       AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + "       AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + "       AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + "       AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + "       AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + "       AND   T.LivrosIcms = " + MSqlStr("X") + " AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + "       AND   G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "       AND   T.Codigo = G.TipoMovimento" + Chr(13)
    SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
    SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
    SQL = SQL + " ORDER BY V.DocumentoData,V.Documento"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT013 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013.EOF) Then
        '************************************************************************************************************************
        TblConsT013.MoveFirst
        While Not (TblConsT013.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013"; "|";                                                                                               '01-Tipo
            Print #1, "0"; "|";                                                                                                  '02-Operação 0-Entrada 1-Saida
            Print #1, "00"; "|";                                                                                                 '03-Finalidade Documento
                      '00' NORMAL
                      '01' DEVOLUÇÃO
                      '02' COMPLEMENTO ICMS
                      '03' COMPLEMENTO IPI
                      '04' COMPLEMENTO FRETE
                      '05' BENEFICIAMENTO
                      '06' NOTA SERVIÇO
           If TblConsT013("ProprioTerceiros") = "T" Then
              Print #1, "1"; "|";                                                                                                '04-Ind.Emitente 0-Propria 1-Terceiro
           Else
              Print #1, "0"; "|";
           End If
           Print #1, Trim(TblConsT013("Referencia")); "|";                                                                       '05-Cod.Participante
           Print #1, PFormat(TblConsT013("SituacaoDocFiscal"), "##"); "|";                                                       '06-Situação Documento
                      '00' REGULAR
                      '01' EXTEMPORANEO
                      '02' CANCELADO
                      '03' CANCELADO EXTEMPORANEO
                      '04' DENEGADO
                      '05' INUTILIZADA
                      '06' COMPLEMENTAR
                      '07' COMPLEMENTAR EXTEMPORANEO
                      '08' REGIME ESPECIAL
           Print #1, Trim(TblConsT013("DocumentoSerie")); "|";                                                                   '07-Serie
           Print #1, "|";                                                                                                        '08-SubSerie
           Print #1, Trim(TblConsT013("Documento")); "|";                                                                        '09-Num.Documento
           Print #1, Format(TblConsT013("DocumentoData"), "YYYYMMDD"); "|";                                                      '10-Data Documento
           Print #1, Trim(TblConsT013("ChaveNfe")); "|";                                                                         '11-Chave Nfe
           If Trim(Right(TblConsT013("CFOP"), 3)) <> "929" Then
              Print #1, Trim(PFormat(TblConsT013("ValorContabil"), "9999999999#,##")); "|";                                      '12-Valor Documento
           Else
              Print #1, Trim(PFormat("0", "9999999999#,##")); "|";
           End If
           Print #1, Trim(PFormat(TblConsT013("IndPgto"), "#")); "|";                                                            '13-Indicador Pagamento 0-Vista  1-Prazo  2-Outros
           Print #1, Trim(PFormat(TblConsT013("Desconto"), "9999999999#,##")); "|";                                              '14-Valor Desconto
           If TblConsT013("DocumentoEspecie") = "NF" Then
              Print #1, "01"; "|";                                                                                               '15-Modelo Fiscal
           Else
              If TblConsT013("DocumentoEspecie") = "FE" Then
                 Print #1, "55"; "|";
              Else
                 Print #1, "00"; "|";
              End If
           End If
           Print #1, Trim(TblConsT013("Documento")); "|";                                                                        '16-Num.Documento
           Print #1, "|";                                                                                                        '17-Cta.Contabil
           Print #1, Trim(PFormat(MVal(TblConsT013("ValorContabil")) + MVal(TblConsT013("Desconto")) - MVal(TblConsT013("DespAces")), "9999999999#,##")); "|";   '18-Valor Mercadoria
           Print #1, Format(TblConsT013("Data"), "YYYYMMDD"); "|";                                                               '19-Data Movimento
           Print #1, Trim(PFormat(TblConsT013("DespAces"), "9999999999#,##")); "|";                                              '20-Valor Desp.Acess
           Print #1, "|";                                                                                                        '21-Arquivo Mestre
           Print #1, "|";                                                                                                        '22-Chave Digital
           If TblConsT013("DocumentoEspecie") = "CT" Or TblConsT013("DocumentoEspecie") = "CE" Then
              Print #1, "0"; "|";                                                                                                '23-Tipo CT  0-CT
           Else
               Print #1, "|";
           End If
           Print #1, "|";                                                                                                        '24-Chave Referencial Complemento
           If TblConsT013("SegFrete") <> 0 Then
              Print #1, "2"; "|";                                                                                                '25-Frete 0-Terceiros 1-Emitente 2-Destinatario 9-Sem Frete
           Else
              Print #1, "9"; "|";
           End If
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '26-Valor Seguro
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '27-Valor Outras Despesas
           Print #1, Trim(PFormat(TblConsT013("SegFrete"), "9999999999#,##")); "|";                                              '28-Valor Frete
           Print #1, "|";                                                                                                        '29-Nat.Frete
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '30-Valor Abatimento ZFM
           Print #1, "|";                                                                                                        '31-Num.Aidf
           Print #1, "|";                                                                                                        '32-Mod.Rmd
           Print #1, "|";                                                                                                        '33-Serie Rmd
           Print #1, "|";                                                                                                        '34-SubSerie Rmd
           Print #1, "|";                                                                                                        '35-Documento Rmd
           Print #1, "|";                                                                                                        '36-Data Rmd
           Print #1, "|";                                                                                                        '37-Participante Rmd
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '38-ValorServiço
           Print #1, "|";                                                                                                        '39-Hora Emissão
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '40-Base Imposto Importação
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '41-Valor Imposto Importação
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '42-Valor Desp.Aduaneiras
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '43-Valor Iof
           Print #1, "|";                                                                                                        '44-Volumes
           Print #1, "|";                                                                                                        '45-Especie Volumes
           Print #1, "|";                                                                                                        '46-Marca Volumes
           Print #1, "|";                                                                                                        '47-Numeração Volumes
           Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                        '48-Peso Liquido
           Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                        '49-Peso Bruto
           Print #1, "|";                                                                                                        '50-Lacre
           Print #1, "|";                                                                                                        '51-Numero Empenho
           Print #1, "|";                                                                                                        '52-Numero Pedido
           Print #1, "|";                                                                                                        '53-Numero Contrato
           Print #1, "|";                                                                                                        '54-Inf.Complementar
           Print #1, "|";                                                                                                        '55-Inf.Complementar Fisco
           If PFormat(TblConsT013("SituacaoDocFiscal"), "##") = "02" Then
              Print #1, Format(TblConsT013("Data"), "YYYYMMDD"); "|";                                                            '56-Data Cancelamento NFE
           Else
              Print #1, "|";
           End If
           Print #1, "|";                                                                                                        '57-Hora Autorização NFE
           Print #1, Format(TblConsT013("DocumentoData"), "YYYYMMDD"); "|";                                                      '58-Data Autorização NFE
           Print #1, "|";                                                                                                        '59-Flag Impressao NFE
           Print #1, Trim(MNull(TblConsT013("Protocolo"))); "|"                                                                  '60-Protocolo NFE
           '********************************************************************************************************************
           T013GEMSAI (TblConsT013("Registro"))
           T013GEMSAP (TblConsT013("Registro"))
           T015GEMS (TblConsT013("Registro"))
           '********************************************************************************************************************
           TblConsT013.MoveNext
        Wend
    End If
    Set TblCons013 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T013GEMSAI(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Gems ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT G.Documento AS Numero," + Chr(13)
    SQL = SQL + " MAX(P.Ordem) AS Parcelas," + Chr(13)
    SQL = SQL + " SUM(NVL(P.Valor,0)) AS Total," + Chr(13)
    SQL = SQL + " SUM(NVL(P.DescontoValor,0)) AS Desconto," + Chr(13)
    SQL = SQL + " SUM(NVL(P.Valor,0)-NVL(P.DescontoValor,0)) AS Liquido" + Chr(13)
    SQL = SQL + " FROM EstGems G,EstGemsPagar P" + Chr(13)
    SQL = SQL + " WHERE G.Registro = P.Registro" + Chr(13)
    SQL = SQL + " AND   G.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " GROUP BY G.Documento"
    Set TblConsT013AI = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AI.EOF) Then
        If TblConsT013AI("Total") <> 0 Then
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AI"; "|";                                                                                             '01-Tipo
            Print #1, "0"; "|";                                                                                                  '02-Ind.Emitente 0-Propria 1-Terceiro
            Print #1, "99"; "|";                                                                                                 '03-Tipo 00-DP 01-CH 03-RC 99-OU
            Print #1, "|";                                                                                                       '04-Descrição
            Print #1, TblConsT013AI("Numero"); "|";                                                                              '05-Numero
            Print #1, TblConsT013AI("Parcelas"); "|";                                                                            '06-Parcelas
            Print #1, Trim(PFormat(TblConsT013AI("Total"), "9999999999#,##")); "|";                                              '07-Valor Total
            Print #1, Trim(PFormat(TblConsT013AI("Desconto"), "9999999999#,##")); "|";                                           '08-Valor Desconto
            Print #1, Trim(PFormat(TblConsT013AI("Liquido"), "9999999999#,##")); "|"                                             '09-Valor Liquido
            '********************************************************************************************************************
            SQL = " SELECT * FROM EstGemsPagar" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + "  ORDER BY Ordem"
            Set TblConsT013AJ = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsT013AJ.EOF) Then
               TblConsT013AJ.MoveFirst
               While Not (TblConsT013AJ.EOF)
                    Print #1, "|";
                    Print #1, "T013AJ"; "|";                                                                                     '01-Tipo
                    Print #1, TblConsT013AJ("Ordem"); "|";                                                                       '02-Parcela
                    Print #1, Format(TblConsT013AJ("Vencimento"), "YYYYMMDD"); "|";                                              '03-Vencimento
                    Print #1, Trim(PFormat(TblConsT013AJ("valor"), "9999999999#,##")); "|"                                       '04-valor
                    TblConsT013AJ.MoveNext
               Wend
            End If
            Set TblConsT013AJ = Nothing
            '********************************************************************************************************************
        End If
    End If
    Set TblConsT013AI = Nothing
End Sub
Private Sub T013GEMSAP(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Gems ...": DoEvents
    '****************************************************************************************************************************
    '******************************************** 02-ICMS ***********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Situacao AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(BaseIcms) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaIcms,0,0,Total-BaseIcms)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorIcms) AS ValorImposto," + Chr(13)
    SQL = SQL + " SUM(IsentoIcms) AS ValorIsento," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS ValorOutras," + Chr(13)
    SQL = SQL + " SUM(ValorIpi) AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       G.Registro AS Registro," + Chr(13)
    SQL = SQL + "       I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + "       G.DocumentoData AS DocumentoData," + Chr(13)
    SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       I.DespAces AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM EstGems G," + Chr(13)
    SQL = SQL + "       EstGemsItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + "       AND   G.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
    '******************************************** 04-ICMS/ST ********************************************************************
    '****************************************************************************************************************************
    
    
    
    
    '****************************************************************************************************************************
    '******************************************** 06-PIS ************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CstPis AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(PisBase) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaPis,0,0,Total)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorPis) AS ValorImposto," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'2',SUM(Total),0) AS ValorIsento," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'3',SUM(Total),0) AS ValorOutras," + Chr(13)
    SQL = SQL + " 0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       G.Registro AS Registro," + Chr(13)
    SQL = SQL + "       I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + "       G.DocumentoData AS DocumentoData," + Chr(13)
    SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       I.DespAces AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM EstGems G," + Chr(13)
    SQL = SQL + "       EstGemsItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + "       AND   G.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " CreditoPis" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "06"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
    '******************************************** 07-COFINS *********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CstCofins AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaCofins,0,0,Total)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorCofins) AS ValorImposto," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'2',SUM(Total),0) AS ValorIsento," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'3',SUM(Total),0) AS ValorOutras," + Chr(13)
    SQL = SQL + " 0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       G.Registro AS Registro," + Chr(13)
    SQL = SQL + "       I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + "       G.DocumentoData AS DocumentoData," + Chr(13)
    SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       I.DespAces AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM EstGems G," + Chr(13)
    SQL = SQL + "       EstGemsItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + "       AND   G.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins," + Chr(13)
    SQL = SQL + " CreditoPis" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "07"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T015GEMS(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T015 - Notas Gems ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " G.Registro AS Registro," + Chr(13)
    SQL = SQL + " I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + " G.DocumentoData AS DocumentoData," + Chr(13)
    SQL = SQL + " G.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " I.Produto AS Produto," + Chr(13)
    SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + " I.Total AS Total," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + " NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + " I.DespAces AS DespAces," + Chr(13)
    SQL = SQL + " I.Cst AS Situacao," + Chr(13)
    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + " B.CodBaseCred AS CodBaseCred," + Chr(13)
    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + " I.Icms AS Icms," + Chr(13)
    SQL = SQL + " I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + " I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " 0 AS AliquotaSt," + Chr(13)
    SQL = SQL + " I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS Ipi," + Chr(13)
    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + " I.CstIpi," + Chr(13)
    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + " I.AliquotaPis AS CreditoPisPer," + Chr(13)
    SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + " I.AliquotaCofins AS CreditoCofinsPer," + Chr(13)
    SQL = SQL + " I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + " EstGemsItem I," + Chr(13)
    SQL = SQL + " LivSTributaria L," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop B" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = B.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + " AND   G.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " ORDER BY G.DocumentoData,G.Registro,I.Sequencia" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsT015 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT015.EOF) Then
        TblConsT015.MoveFirst
        While Not (TblConsT015.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015"; "|";                                                                                              '01-Tipo
            '********************************************************************************************************************
            Print #1, Trim(TblConsT015("Sequencia")); "|";                                                                      '02-Sequencial
            Print #1, Trim(TblConsT015("Referencia")); "|";                                                                     '03-Codigo Produto
            Print #1, Trim(TblConsT015("ProdutoNome")); "|";                                                                    '04-Descrição
            Print #1, Trim(PFormat(MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")), "9999999999#,##")); "|"; '05-Valor Total
            Print #1, Trim(PFormat(TblConsT015("Desconto"), "9999999999#,##")); "|";                                           '06-Valor do Desconto
            Print #1, Trim(TblConsT015("CodBaseCred")); "|";                                                                    '07-NatBaseCred
            If Left(TblConsT015("Cfop"), 1) <> "3" Then
                Print #1, "0"; "|";                                                                                             '08-Indicador Origem
            Else
                Print #1, "1"; "|";
            End If
                        '0-Interno
                        '1-Importação
            Print #1, "|";                                                                                                      '09-Conta Contabil
            Print #1, "|";                                                                                                      '10-Centro de Custo
            Print #1, Trim(PFormat(TblConsT015("Quantidade"), "9999999#,#####")); "|";                                          '11-Quantidade do Item
            Print #1, Trim(TblConsT015("ProdutoUn")); "|";                                                                      '12-Unidade
            Print #1, Trim(TblConsT015("Cfop")); "|";                                                                           '13-Cfop
            Print #1, Trim(TblConsT015("TipoMovimento")); "|";                                                                  '14-TipoMovimento
            Print #1, "0"; "|";                                                                                                 '15-Indicador Ipi
                        '0-Mensal
                        '1-Decendial
            Print #1, "|";                                                                                                      '16-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '17-Valor Unidade Trib.IPI
            Print #1, Trim(PFormat(0, "9999999#,#####")); "|";                                                                  '18-Quant Unidade Trib.IPI
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Outros Valores
            If Trim(TblConsLivEmpresa("RegApur")) = "2" Then
                Print #1, "0"; "|";                                                                                             '20-Ind.Receita
            Else
                Print #1, "1"; "|";
            End If
                        '0-Real
                        '1-Presumido
            Print #1, "|";                                                                                                      '21-Cod.Selo Ipi
            Print #1, Trim(PFormat(0, "9999999999#")); "|";                                                                     '22-Qtq.Selo Ipi
            Print #1, Trim(PFormat(TblConsT015("BaseIcmsSt"), "9999999999#,##")); "|";                                          '23-Base ST
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '24-Icms ST Destino
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '25-Icms ST Complementar
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '26-Base Calculo Substituido
            Print #1, "|";                                                                                                      '27-Valor Imposto Substituido
            Print #1, "|";                                                                                                      '28-Origem
            If Left(TblConsT015("Cfop"), 1) <> "3" Then
                Print #1, "0"; "|";
            Else
                Print #1, "2"; "|";
            End If
                        '0-Nacional
                        '1-Estrangeira Distribuidor
                        '2-Importação DIreta
            Print #1, "0"; "|";                                                                                                 '29-Mov.Fisica
                        '0-Sim
                        '1-Não
            Print #1, "0"; "|";                                                                                                 '30-Estoque
                        '0-Proprio
                        '1-Terceiros
                        '2-Outros
            Print #1, Trim(PFormat((MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")) / (TblConsT015("Quantidade"))), "9999999999#,##")); "|"; '31-Valor Unitario
            Print #1, "|";                                                                                                      '32-Codigo.Serviço
            Print #1, "|";                                                                                                      '33-Csosn-Para Simples
            Print #1, "|";                                                                                                      '34-Inf.Complementares
            Print #1, Trim(PFormat(MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")), "9999999999#,##")); "|" '35-Valor Contabil
            '********************************************************************************************************************
            T015GEMSAE Registro, TblConsT015("Produto")
            '********************************************************************************************************************
            TblConsT015.MoveNext
        Wend
    End If
    Set TblConsT015 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T015GEMSAE(ByVal Registro As String, ByVal Produto As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Gems ...": DoEvents
    '****************************************************************************************************************************
    '********************************************* 02-ICMS **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + " G.Registro AS Registro," + Chr(13)
    SQL = SQL + " I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + " G.DocumentoData AS DocumentoData," + Chr(13)
    SQL = SQL + " G.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " I.Produto AS Produto," + Chr(13)
    SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + " I.Total AS ValorTotal," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + " NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + " I.DespAces AS DespAces," + Chr(13)
    SQL = SQL + " I.Cst AS Cst," + Chr(13)
    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + " DECODE(I.Icms,0,0,I.Total-I.BaseIcms) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + " I.Reducao AS Reducao," + Chr(13)
    SQL = SQL + " DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + " DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + " I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + " I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " 0 AS AliquotaSt," + Chr(13)
    SQL = SQL + " I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + " I.CstIpi," + Chr(13)
    SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + " DECODE(I.AliquotaPis,0,0,I.Total) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoPis,'2',I.Total,0) AS PisValorIsento," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoPis,'3',I.Total,0) AS PisValorOutras," + Chr(13)
    SQL = SQL + " 0 AS PisValorNaoTributado," + Chr(13)
    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + " I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + " DECODE(I.AliquotaCofins,0,0,I.Total) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoCofins,'2',I.Total,0) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoCofins,'3',I.Total,0) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + " 0 AS CofinsValorNaoTributado," + Chr(13)
    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + " I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + " I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + " EstGemsItem I," + Chr(13)
    SQL = SQL + " LivSTributaria L," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + " AND   G.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Produto =  " + MSqlStr(Produto) + Chr(13)
    Set TblConsT015AE = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT015AE.EOF) Then
        TblConsT015AE.MoveFirst
        While Not (TblConsT015AE.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("Cst"); "|";                                                                                '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(TblConsT015AE("Reducao"), "9999999999#,##")); "|";                                           '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("BaseIcms"), "9999999999#,##")); "|";                                          '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("BaseNaoTributada"), "9999999999#,##")); "|";                                  '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaIcms"), "99#,##")); "|";                                              '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorIcms"), "9999999999#,##")); "|";                                         '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("IsentoIcms"), "9999999999#,##")); "|";                                        '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("OutrasIcms"), "9999999999#,##")); "|";                                        '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("ValorNaoTributado"), "9999999999#,##")); "|";                                 '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 04-ICMS/ST *******************************************************************
            '********************************************************************************************************************
            
            '********************************************************************************************************************
            '************************************* 06-PIS ***********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                            '01-Tipo
            Print #1, "06"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("CstPis"); "|";                                                                             '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("PisBase"), "9999999999#,##")); "|";                                           '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("PisBaseNaoTributada"), "9999999999#,##")); "|";                               '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaPis"), "99#,##")); "|";                                               '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorPis"), "9999999999#,##")); "|";                                          '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("PisValorIsento"), "9999999999#,##")); "|";                                    '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("PisValorOutras"), "9999999999#,##")); "|";                                    '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("PisValorNaoTributado"), "9999999999#,##")); "|";                              '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 07-COFINS ********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                            '01-Tipo
            Print #1, "07"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("CstCofins"); "|";                                                                          '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("CofinsBase"), "9999999999#,##")); "|";                                        '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("CofinsBaseNaoTributada"), "9999999999#,##")); "|";                            '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaCofins"), "99#,##")); "|";                                            '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorCofins"), "9999999999#,##")); "|";                                       '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorIsento"), "9999999999#,##")); "|";                                 '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorOutras"), "9999999999#,##")); "|";                                 '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorNaoTributado"), "9999999999#,##")); "|";                           '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            TblConsT015AE.MoveNext
        Wend
    End If
    Set TblConsT015AE = Nothing
End Sub
Private Sub T013PED()
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Pedidos ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = ""
    SQL = SQL + " SELECT C.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Registro," + Chr(13)
    SQL = SQL + "       P.Destinatario AS DocumentoEmitente," + Chr(13)
    SQL = SQL + "       DECODE (P.ChaveNfe,Null,'NF','FE') AS DocumentoEspecie," + Chr(13)
    SQL = SQL + "       P.Serie AS DocumentoSerie," + Chr(13)
    SQL = SQL + "       P.Nota AS Documento," + Chr(13)
    SQL = SQL + "       P.ChaveNfe," + Chr(13)
    SQL = SQL + "       NULL AS Protocolo," + Chr(13)
    SQL = SQL + "       'P' AS ProprioTerceiros," + Chr(13)
    SQL = SQL + "       P.IndPgto," + Chr(13)
    SQL = SQL + "       P.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + "       P.DataMovimento AS Data," + Chr(13)
    SQL = SQL + "       P.ValorContabil," + Chr(13)
    SQL = SQL + "       P.Cfop," + Chr(13)
    SQL = SQL + "       NVL(P.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + "       P.ValorTotal," + Chr(13)
    SQL = SQL + "       P.SegFrete," + Chr(13)
    SQL = SQL + "       P.DespAces," + Chr(13)
    SQL = SQL + "       P.BaseIcms," + Chr(13)
    SQL = SQL + "       P.Icms," + Chr(13)
    SQL = SQL + "       P.IcmsSt," + Chr(13)
    SQL = SQL + "       '' AS InfComplementar," + Chr(13)
    SQL = SQL + "       P.Ipi," + Chr(13)
    SQL = SQL + "       P.ValorPis," + Chr(13)
    SQL = SQL + "       P.ValorCofins," + Chr(13)
    SQL = SQL + "       P.Observacao, " + Chr(13)
    SQL = SQL + "       P.SituacaoDocFiscal, " + Chr(13)
    SQL = SQL + "       '' AS Importacao," + Chr(13)
    SQL = SQL + "       '' AS ImportacaoNumero" + Chr(13)
    SQL = SQL + "       FROM VendaPedido P, CadTipoMovimento T" + Chr(13)
    SQL = SQL + "       WHERE P.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   T.Codigo = P.TipoMovimento " + Chr(13)
    SQL = SQL + "       AND   P.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + "       AND   P.EntSai = 'S'" + Chr(13)
    SQL = SQL + "       AND   T.LivrosIcms = 'X' " + Chr(13)
    SQL = SQL + "      ) V,CodPessoas C" + Chr(13)
    SQL = SQL + " WHERE V.DocumentoEmitente = C.Codigo" + Chr(13)
    SQL = SQL + " AND C.Tipo='DES'" + Chr(13)
    SQL = SQL + " ORDER BY V.Data,V.Documento"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT013 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013.EOF) Then
        '************************************************************************************************************************
        TblConsT013.MoveFirst
        While Not (TblConsT013.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013"; "|";                                                                                               '01-Tipo
            Print #1, "1"; "|";                                                                                                  '02-Operação 0-Entrada 1-Saida
            Print #1, "00"; "|";                                                                                                 '03-Finalidade Documento
                      '00' NORMAL
                      '01' DEVOLUÇÃO
                      '02' COMPLEMENTO ICMS
                      '03' COMPLEMENTO IPI
                      '04' COMPLEMENTO FRETE
                      '05' BENEFICIAMENTO
                      '06' NOTA SERVIÇO
           If TblConsT013("ProprioTerceiros") = "T" Then
              Print #1, "1"; "|";                                                                                               '04-Ind.Emitente 0-Propria 1-Terceiro
           Else
              Print #1, "0"; "|";
           End If
           Print #1, Trim(TblConsT013("Referencia")); "|";                                                                      '05-Cod.Participante
           Print #1, PFormat(TblConsT013("SituacaoDocFiscal"), "##"); "|";                                                      '06-Situação Documento
                      '00' REGULAR
                      '01' EXTEMPORANEO
                      '02' CANCELADO
                      '03' CANCELADO EXTEMPORANEO
                      '04' DENEGADO
                      '05' INUTILIZADA
                      '06' COMPLEMENTAR
                      '07' COMPLEMENTAR EXTEMPORANEO
                      '08' REGIME ESPECIAL
           Print #1, Trim(TblConsT013("DocumentoSerie")); "|";                                                                  '07-Serie
           Print #1, "|";                                                                                                       '08-SubSerie
           Print #1, Trim(TblConsT013("Documento")); "|";                                                                       '09-Num.Documento
           Print #1, Format(TblConsT013("DocumentoData"), "YYYYMMDD"); "|";                                                     '10-Data Documento
           Print #1, Trim(TblConsT013("ChaveNfe")); "|";                                                                        '11-Chave Nfe
           If Trim(Right(TblConsT013("CFOP"), 3)) <> "929" Then
              Print #1, Trim(PFormat(TblConsT013("ValorContabil"), "9999999999#,##")); "|";                                     '12-Valor Documento
           Else
              Print #1, Trim(PFormat("0", "9999999999#,##")); "|";
           End If
           Print #1, Trim(PFormat(TblConsT013("IndPgto"), "#")); "|";                                                           '13-Indicador Pagamento 0-Vista  1-Prazo  2-Outros
           Print #1, Trim(PFormat(TblConsT013("Desconto"), "9999999999#,##")); "|";                                             '14-Valor Desconto
           If TblConsT013("DocumentoEspecie") = "NF" Then
              Print #1, "01"; "|";                                                                                              '15-Modelo Fiscal
           Else
              If TblConsT013("DocumentoEspecie") = "FE" Then
                 Print #1, "55"; "|";
              Else
                 Print #1, "00"; "|";
              End If
           End If
           Print #1, Trim(TblConsT013("Documento")); "|";                                                                       '16-Num.Documento
           Print #1, "|";                                                                                                       '17-Cta.Contabil
           Print #1, Trim(PFormat(MVal(TblConsT013("ValorContabil")) + MVal(TblConsT013("Desconto")) - MVal(TblConsT013("DespAces")), "9999999999#,##")); "|";   '18-Valor Mercadoria
           Print #1, Format(TblConsT013("Data"), "YYYYMMDD"); "|";                                                              '19-Data Movimento
           Print #1, Trim(PFormat(TblConsT013("DespAces"), "9999999999#,##")); "|";                                             '20-Valor Desp.Acess
           Print #1, "|";                                                                                                       '21-Arquivo Mestre
           Print #1, "|";                                                                                                       '22-Chave Digital
           Print #1, "|";                                                                                                       '23-Tipo CT  0-CT
           Print #1, "|";                                                                                                       '24-Chave Referencial Complemento
           If TblConsT013("SegFrete") <> 0 Then
              Print #1, "2"; "|";                                                                                               '25-Frete 0-Terceiros 1-Emitente 2-Destinatario 9-Sem Frete
           Else
              Print #1, "9"; "|";
           End If
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '26-Valor Seguro
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '27-Valor Outras Despesas
           Print #1, Trim(PFormat(TblConsT013("SegFrete"), "9999999999#,##")); "|";                                             '28-Valor Frete
           Print #1, "|";                                                                                                       '29-Nat.Frete
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '30-Valor Abatimento ZFM
           Print #1, "|";                                                                                                       '31-Num.Aidf
           Print #1, "|";                                                                                                       '32-Mod.Rmd
           Print #1, "|";                                                                                                       '33-Serie Rmd
           Print #1, "|";                                                                                                       '34-SubSerie Rmd
           Print #1, "|";                                                                                                       '35-Documento Rmd
           Print #1, "|";                                                                                                       '36-Data Rmd
           Print #1, "|";                                                                                                       '37-Participante Rmd
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '38-ValorServiço
           Print #1, "|";                                                                                                       '39-Hora Emissão
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '40-Base Imposto Importação
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '41-Valor Imposto Importação
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '42-Valor Desp.Aduaneiras
           Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '43-Valor Iof
           Print #1, "|";                                                                                                       '44-Volumes
           Print #1, "|";                                                                                                       '45-Especie Volumes
           Print #1, "|";                                                                                                       '46-Marca Volumes
           Print #1, "|";                                                                                                       '47-Numeração Volumes
           Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '48-Peso Liquido
           Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '49-Peso Bruto
           Print #1, "|";                                                                                                       '50-Lacre
           Print #1, "|";                                                                                                       '51-Numero Empenho
           Print #1, "|";                                                                                                       '52-Numero Pedido
           Print #1, "|";                                                                                                       '53-Numero Contrato
           Print #1, "|";                                                                                                       '54-Inf.Complementar
           Print #1, "|";                                                                                                       '55-Inf.Complementar Fisco
           If PFormat(TblConsT013("SituacaoDocFiscal"), "##") = "02" Then
              Print #1, Format(TblConsT013("Data"), "YYYYMMDD"); "|";                                                           '56-Data Cancelamento NFE
           Else
              Print #1, "|";
           End If
           Print #1, "|";                                                                                                       '57-Hora Autorização NFE
           Print #1, Format(TblConsT013("Data"), "YYYYMMDD"); "|";                                                              '58-Data Autorização NFE
           Print #1, "|";                                                                                                       '59-Flag Impressao NFE
           Print #1, Trim(MNull(TblConsT013("Protocolo"))); "|"                                                                 '60-Protocolo NFE
           '********************************************************************************************************************
           T013PEDAI (TblConsT013("Registro"))
           T013PEDAP (TblConsT013("Registro"))
           T015PED (TblConsT013("Registro"))
           '********************************************************************************************************************
           TblConsT013.MoveNext
        Wend
    End If
    Set TblCons013 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T013PEDAI(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Pedidos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT V.Nota AS Numero," + Chr(13)
    SQL = SQL + " MAX(P.Ordem) AS Parcelas," + Chr(13)
    SQL = SQL + " SUM(NVL(P.Valor,0)) AS Total," + Chr(13)
    SQL = SQL + " SUM(NVL(P.DescontoValor,0)) AS Desconto," + Chr(13)
    SQL = SQL + " SUM(NVL(P.Valor,0)-NVL(P.DescontoValor,0)) AS Liquido" + Chr(13)
    SQL = SQL + " FROM VendaPedido V,VendaPedidoParcela P" + Chr(13)
    SQL = SQL + " WHERE V.Registro = P.Registro" + Chr(13)
    SQL = SQL + " AND   V.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " GROUP BY V.Nota"
    Set TblConsT013AI = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AI.EOF) Then
        If TblConsT013AI("Total") <> 0 Then
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AI"; "|";                                                                                             '01-Tipo
            Print #1, "0"; "|";                                                                                                  '02-Ind.Emitente 0-Propria 1-Terceiro
            Print #1, "99"; "|";                                                                                                 '03-Tipo 00-DP 01-CH 03-RC 99-OU
            Print #1, "|";                                                                                                       '04-Descrição
            Print #1, TblConsT013AI("Numero"); "|";                                                                              '05-Numero
            Print #1, TblConsT013AI("Parcelas"); "|";                                                                            '06-Parcelas
            Print #1, Trim(PFormat(TblConsT013AI("Total"), "9999999999#,##")); "|";                                              '07-Valor Total
            Print #1, Trim(PFormat(TblConsT013AI("Desconto"), "9999999999#,##")); "|";                                           '08-Valor Desconto
            Print #1, Trim(PFormat(TblConsT013AI("Liquido"), "9999999999#,##")); "|"                                             '09-Valor Liquido
            '********************************************************************************************************************
            SQL = " SELECT * FROM VendaPedidoParcela" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " ORDER BY Ordem"
            Set TblConsT013AJ = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsT013AJ.EOF) Then
               TblConsT013AJ.MoveFirst
               While Not (TblConsT013AJ.EOF)
                    Print #1, "|";
                    Print #1, "T013AJ"; "|";                                                                                     '01-Tipo
                    Print #1, TblConsT013AJ("Ordem"); "|";                                                                       '02-Parcela
                    Print #1, Format(TblConsT013AJ("Vencimento"), "YYYYMMDD"); "|";                                              '03-Vencimento
                    Print #1, Trim(PFormat(TblConsT013AJ("valor"), "9999999999#,##")); "|"                                       '04-valor
                    TblConsT013AJ.MoveNext
               Wend
            End If
            Set TblConsT013AJ = Nothing
            '********************************************************************************************************************
        End If
    End If
    Set TblConsT013AI = Nothing
End Sub
Private Sub T013PEDAP(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Pedidos ...": DoEvents
    '****************************************************************************************************************************
    '******************************************** 02-ICMS ***********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Situacao AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(BaseIcms) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaIcms,0,0,Total-BaseIcms)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorIcms) AS ValorImposto," + Chr(13)
    SQL = SQL + " SUM(IsentoIcms) AS ValorIsento," + Chr(13)
    SQL = SQL + " SUM(OutrasIcms) AS ValorOutras," + Chr(13)
    SQL = SQL + " SUM(ValorIpi) AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       P.Registro AS Registro," + Chr(13)
    SQL = SQL + "       LPAD(ROWNUM,4,'0') AS Sequencia," + Chr(13)
    SQL = SQL + "       P.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + "       P.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       0 AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM VendaPedido P," + Chr(13)
    SQL = SQL + "       VendaPedidoItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + "       AND   P.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
    '******************************************** 04-ICMS/ST ********************************************************************
    '****************************************************************************************************************************
    
    
    
    
    '****************************************************************************************************************************
    '******************************************** 06-PIS ************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CstPis AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(PisBase) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaPis,0,0,Total)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorPis) AS ValorImposto," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'2',SUM(Total),0) AS ValorIsento," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'3',SUM(Total),0) AS ValorOutras," + Chr(13)
    SQL = SQL + " 0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       P.Registro AS Registro," + Chr(13)
    SQL = SQL + "       LPAD(ROWNUM,4,'0') AS Sequencia," + Chr(13)
    SQL = SQL + "       P.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + "       P.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       0 AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM VendaPedido P," + Chr(13)
    SQL = SQL + "       VendaPedidoItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + "       AND   P.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " CreditoPis" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaPis" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "06"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
    '******************************************** 07-COFINS *********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CstCofins AS Cst," + Chr(13)
    SQL = SQL + " Cfop AS Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins AS Aliquota," + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM(DECODE(AliquotaCofins,0,0,Total)) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(ValorCofins) AS ValorImposto," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'2',SUM(Total),0) AS ValorIsento," + Chr(13)
    SQL = SQL + " DECODE (CreditoPis,'3',SUM(Total),0) AS ValorOutras," + Chr(13)
    SQL = SQL + " 0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(Total) AS ValorTotal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       P.Registro AS Registro," + Chr(13)
    SQL = SQL + "       LPAD(ROWNUM,4,'0') AS Sequencia," + Chr(13)
    SQL = SQL + "       P.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + "       P.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS Total," + Chr(13)
    SQL = SQL + "       I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       0 AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Situacao," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + "       I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + "       I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM VendaPedido P," + Chr(13)
    SQL = SQL + "       VendaPedidoItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE P.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + "       AND   P.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY"
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins," + Chr(13)
    SQL = SQL + " CreditoPis" + Chr(13)
    SQL = SQL + " ORDER BY"
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaCofins" + Chr(13)
    Set TblConsT013AP = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT013AP.EOF) Then
       TblConsT013AP.MoveFirst
       While Not (TblConsT013AP.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T013AP"; "|";                                                                                             '01-Tipo
            Print #1, "07"; "|";                                                                                                 '02-Codigo Tributo
                        '01-ISSQN
                        '02-ICMS
                        '03-ICMS COMPLEMENTAR
                        '04-ICMS/ST
                        '05-IPI
                        '06-PIS
                        '07-COFINS
                        '08-PIS/ST
                        '09-COFINS/ST
                        '10-PIS RETENCAO
                        '11-COFINS RETENCAO
                        '12-IR
                        '13-PREVIDENCIA
                        '14-PIS IMPORTACAO
                        '15-COFINS IMPORTACAO
                        '16-ISSQN RETIDO
                        '17-ICMS ANTECIPADO
                        '18-CSLL"
            Print #1, Trim(PFormat(TblConsT013AP("BaseCalculo"), "9999999999#,##")); "|";                                        '03-Base de Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                       '04-Base Quantidade
            Print #1, Trim(PFormat(TblConsT013AP("BaseNaoTributada"), "9999999999#,##")); "|";                                   '05-Base Não Tributada
            Print #1, Trim(PFormat(TblConsT013AP("ValorImposto"), "9999999999#,##")); "|";                                       '06-Valor do Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '07-Valor da Pauta
            Print #1, Trim(PFormat(TblConsT013AP("ValorIsento"), "9999999999#,##")); "|";                                        '08-Valor Isento
            Print #1, Trim(PFormat(TblConsT013AP("ValorOutras"), "9999999999#,##")); "|";                                        '09-Valor Outros
            Print #1, Trim(PFormat(TblConsT013AP("ValorNaoTributado"), "9999999999#,##")); "|";                                  '10-Valor Não Tributado
            Print #1, TblConsT013AP("Cst"); "|";                                                                                 '11-Cst
            Print #1, TblConsT013AP("Cfop"); "|";                                                                                '12-Cfop
            Print #1, Trim(PFormat(TblConsT013AP("Aliquota"), "99#,##")); "|";                                                   '13-Aliquota
            Print #1, "|";                                                                                                       '14-Cod.Serviço
            Print #1, Trim(PFormat(TblConsT013AP("ValorTotal"), "9999999999#,##")); "|"                                          '15-Valor Total
            TblConsT013AP.MoveNext
        Wend
    End If
    Set TblConsT013AP = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T015PED(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Pedidos ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " V.Registro AS Registro," + Chr(13)
    SQL = SQL + " LPAD(ROWNUM,4,'0') AS Sequencia," + Chr(13)
    SQL = SQL + " V.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + " V.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " I.Produto AS Produto," + Chr(13)
    SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + " I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + " I.Total AS Total," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + " NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + " 0 AS DespAces," + Chr(13)
    SQL = SQL + " I.Cst AS Situacao," + Chr(13)
    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + " B.CodBaseCred AS CodBaseCred," + Chr(13)
    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + " I.Icms AS Icms," + Chr(13)
    SQL = SQL + " I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + " I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " 0 AS AliquotaSt," + Chr(13)
    SQL = SQL + " I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS Ipi," + Chr(13)
    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + " I.CstIpi," + Chr(13)
    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + " I.AliquotaPis AS CreditoPisPer," + Chr(13)
    SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + " I.AliquotaCofins AS CreditoCofinsPer," + Chr(13)
    SQL = SQL + " I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM VendaPedido V," + Chr(13)
    SQL = SQL + " VendaPedidoItem I," + Chr(13)
    SQL = SQL + " LivSTributaria L," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop B" + Chr(13)
    SQL = SQL + " WHERE V.DataPedido BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   V.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = B.Codigo" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + " AND   V.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " ORDER BY V.DataPedido,V.Registro,LPAD(ROWNUM,4,'0')" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsT015 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT015.EOF) Then
        TblConsT015.MoveFirst
        While Not (TblConsT015.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015"; "|";                                                                                             '01-Tipo
            '********************************************************************************************************************
            Print #1, Trim(TblConsT015("Sequencia")); "|";                                                                     '02-Sequencial
            Print #1, Trim(TblConsT015("Referencia")); "|";                                                                    '03-Codigo Produto
            Print #1, Trim(TblConsT015("ProdutoNome")); "|";                                                                   '04-Descrição
            Print #1, Trim(PFormat(MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")), "9999999999#,##")); "|"; '05-Valor Total
            Print #1, Trim(PFormat(TblConsT015("Desconto"), "9999999999#,##")); "|";                                           '06-Valor do Desconto
            Print #1, Trim(TblConsT015("CodBaseCred")); "|";                                                                   '07-NatBaseCred
            If Left(TblConsT015("Cfop"), 1) <> "3" Then
                Print #1, "0"; "|";                                                                                             '08-Indicador Origem
            Else
                Print #1, "1"; "|";
            End If
                        '0-Interno
                        '1-Importação
            Print #1, "|";                                                                                                      '09-Conta Contabil
            Print #1, "|";                                                                                                      '10-Centro de Custo
            Print #1, Trim(PFormat(TblConsT015("Quantidade"), "9999999#,#####")); "|";                                          '11-Quantidade do Item
            Print #1, Trim(TblConsT015("ProdutoUn")); "|";                                                                      '12-Unidade
            Print #1, Trim(TblConsT015("Cfop")); "|";                                                                           '13-Cfop
            Print #1, Trim(TblConsT015("TipoMovimento")); "|";                                                                  '14-TipoMovimento
            Print #1, "0"; "|";                                                                                                 '15-Indicador Ipi
                        '0-Mensal
                        '1-Decendial
            Print #1, "|";                                                                                                      '16-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '17-Valor Unidade Trib.IPI
            Print #1, Trim(PFormat(0, "9999999#,#####")); "|";                                                                  '18-Quant Unidade Trib.IPI
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Outros Valores
            If Trim(TblConsLivEmpresa("RegApur")) = "2" Then
                Print #1, "0"; "|";                                                                                             '20-Ind.Receita
            Else
                Print #1, "1"; "|";
            End If
                        '0-Real
                        '1-Presumido
            Print #1, "|";                                                                                                      '21-Cod.Selo Ipi
            Print #1, Trim(PFormat(0, "9999999999#")); "|";                                                                     '22-Qtq.Selo Ipi
            Print #1, Trim(PFormat(TblConsT015("BaseIcmsSt"), "9999999999#,##")); "|";                                          '23-Base ST
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '24-Icms ST Destino
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '25-Icms ST Complementar
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '26-Base Calculo Substituido
            Print #1, "|";                                                                                                      '27-Valor Imposto Substituido
            Print #1, "|";                                                                                                      '28-Origem
            If Left(TblConsT015("Cfop"), 1) <> "3" Then
                Print #1, "0"; "|";
            Else
                Print #1, "2"; "|";
            End If
                        '0-Nacional
                        '1-Estrangeira Distribuidor
                        '2-Importação DIreta
            Print #1, "0"; "|";                                                                                                 '29-Mov.Fisica
                        '0-Sim
                        '1-Não
            Print #1, "0"; "|";                                                                                                 '30-Estoque
                        '0-Proprio
                        '1-Terceiros
                        '2-Outros
            Print #1, Trim(PFormat((MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")) / (TblConsT015("Quantidade"))), "9999999999#,##")); "|"; '31-Valor Unitario
            Print #1, "|";                                                                                                      '32-Codigo.Serviço
            Print #1, "|";                                                                                                      '33-Csosn-Para Simples
            Print #1, "|";                                                                                                      '34-Inf.Complementares
            Print #1, Trim(PFormat(MVal(TblConsT015("ValorMerc")) + MVal(TblConsT015("Desconto")) - MVal(TblConsT015("DespAces")) - MVal(TblConsT015("Ipi")) - MVal(TblConsT015("ValorIcmsSt")), "9999999999#,##")); "|" '35-Valor Contabil
            '********************************************************************************************************************
            T015PEDAE Registro, TblConsT015("Produto")
            '********************************************************************************************************************
            TblConsT015.MoveNext
        Wend
    End If
    Set TblConsT015 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T015PEDAE(ByVal Registro As String, ByVal Produto As String)
    '****************************************************************************************************************************
    LblMns = "T013 - Notas Pedidos ...": DoEvents
    '****************************************************************************************************************************
    '********************************************* 02-ICMS **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + " V.Registro AS Registro," + Chr(13)
    SQL = SQL + " LPAD(ROWNUM,4,'0') AS Sequencia," + Chr(13)
    SQL = SQL + " V.DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + " V.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + " I.Produto AS Produto," + Chr(13)
    SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + " I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + " I.Total AS ValorTotal," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Custo AS Custo," + Chr(13)
    SQL = SQL + " NVL(I.Total,0) AS ValorMerc, " + Chr(13)
    SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + " 0 AS DespAces," + Chr(13)
    SQL = SQL + " I.Cst AS Cst," + Chr(13)
    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
    SQL = SQL + " DECODE(I.Icms,0,0,I.Total-I.BaseIcms) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " I.Icms AS AliquotaIcms," + Chr(13)
    SQL = SQL + " I.Reducao AS Reducao," + Chr(13)
    SQL = SQL + " DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + " DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + " I.IcmsSt AS IcmsSt," + Chr(13)
    SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + " I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " 0 AS AliquotaSt," + Chr(13)
    SQL = SQL + " I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
    SQL = SQL + " I.CstIpi," + Chr(13)
    SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS ValorIpi," + Chr(13)
    SQL = SQL + " I.Ipi AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + " DECODE(I.AliquotaPis,0,0,I.Total) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoPis,'2',I.Total,0) AS PisValorIsento," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoPis,'3',I.Total,0) AS PisValorOutras," + Chr(13)
    SQL = SQL + " 0 AS PisValorNaoTributado," + Chr(13)
    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + " I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + " DECODE(I.AliquotaCofins,0,0,I.Total) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoCofins,'2',I.Total,0) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + " DECODE (P.CreditoCofins,'3',I.Total,0) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + " 0 AS CofinsValorNaoTributado," + Chr(13)
    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + " I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + " I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM VendaPedido V," + Chr(13)
    SQL = SQL + " VendaPedidoItem I," + Chr(13)
    SQL = SQL + " LivSTributaria L," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + " AND   V.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Produto =  " + MSqlStr(Produto) + Chr(13)
    Set TblConsT015AE = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT015AE.EOF) Then
        TblConsT015AE.MoveFirst
        While Not (TblConsT015AE.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("Cst"); "|";                                                                                '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(TblConsT015AE("Reducao"), "9999999999#,##")); "|";                                           '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("BaseIcms"), "9999999999#,##")); "|";                                          '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("BaseNaoTributada"), "9999999999#,##")); "|";                                  '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaIcms"), "99#,##")); "|";                                              '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorIcms"), "9999999999#,##")); "|";                                         '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("IsentoIcms"), "9999999999#,##")); "|";                                        '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("OutrasIcms"), "9999999999#,##")); "|";                                        '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("ValorNaoTributado"), "9999999999#,##")); "|";                                 '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 04-ICMS/ST *******************************************************************
            '********************************************************************************************************************
            
            '********************************************************************************************************************
            '************************************* 06-PIS ***********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                            '01-Tipo
            Print #1, "06"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("CstPis"); "|";                                                                             '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("PisBase"), "9999999999#,##")); "|";                                           '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("PisBaseNaoTributada"), "9999999999#,##")); "|";                               '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaPis"), "99#,##")); "|";                                               '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorPis"), "9999999999#,##")); "|";                                          '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("PisValorIsento"), "9999999999#,##")); "|";                                    '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("PisValorOutras"), "9999999999#,##")); "|";                                    '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("PisValorNaoTributado"), "9999999999#,##")); "|";                              '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 07-COFINS ********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T015AE"; "|";                                                                                            '01-Tipo
            Print #1, "07"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT015AE("CstCofins"); "|";                                                                          '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT015AE("CofinsBase"), "9999999999#,##")); "|";                                        '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT015AE("CofinsBaseNaoTributada"), "9999999999#,##")); "|";                            '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT015AE("AliquotaCofins"), "99#,##")); "|";                                            '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT015AE("ValorCofins"), "9999999999#,##")); "|";                                       '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorIsento"), "9999999999#,##")); "|";                                 '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorOutras"), "9999999999#,##")); "|";                                 '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT015AE("CofinsValorNaoTributado"), "9999999999#,##")); "|";                           '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            TblConsT015AE.MoveNext
        Wend
    End If
    Set TblConsT015AE = Nothing
End Sub
Private Sub T078()
    '****************************************************************************************************************************
    LblMns = "T078 - Sat ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT V.Ecf" + Chr(13)
    SQL = SQL + " FROM VendaEcf V, LivEcf E" + Chr(13)
    SQL = SQL + " WHERE V.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   E.Ecf = V.Ecf" + Chr(13)
    SQL = SQL + " AND   E.Tipo = '2D'" + Chr(13)
    SQL = SQL + " ORDER BY V.Ecf" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT078 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT078.EOF) Then
        '************************************************************************************************************************
        TblConsT078.MoveFirst
        While Not (TblConsT078.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T078"; "|";                                                                                             '01-Tipo
            Print #1, TblConsT078("Ecf"); "|"                                                                                  '02-NumeroEcf
           '********************************************************************************************************************
           T078AA (TblConsT078("Ecf"))
           '********************************************************************************************************************
           TblConsT078.MoveNext
        Wend
    End If
    Set TblCons013 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T078AA(Ecf As String)
    '****************************************************************************************************************************
    LblMns = "T078 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  V.Registro," + Chr(13)
    SQL = SQL + "  V.Data," + Chr(13)
    SQL = SQL + "  L.Modelo," + Chr(13)
    SQL = SQL + "  L.Fabricante," + Chr(13)
    SQL = SQL + "  L.Serial," + Chr(13)
    SQL = SQL + "  V.Contador," + Chr(13)
    SQL = SQL + "  V.ContadorZ," + Chr(13)
    SQL = SQL + "  V.ContadorOrdem," + Chr(13)
    SQL = SQL + "  V.GtFinal," + Chr(13)
    SQL = SQL + "  V.ValorContabil," + Chr(13)
    SQL = SQL + "  V.Cancelado," + Chr(13)
    SQL = SQL + "  V.Desconto" + Chr(13)
    SQL = SQL + "  FROM VendaEcf V, LivEcf L" + Chr(13)
    SQL = SQL + "  WHERE  V.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "  AND   V.Ecf = L.Ecf" + Chr(13)
    SQL = SQL + "  AND   V.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "  AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   L.Ecf = " + MSqlStr(Ecf) + Chr(13)
    SQL = SQL + "  ORDER BY" + Chr(13)
    SQL = SQL + "  V.Ecf," + Chr(13)
    SQL = SQL + "  V.Data" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT078 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT078.EOF) Then
        '************************************************************************************************************************
        TblConsT078.MoveFirst
        While Not (TblConsT078.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " MIN(Cupom) AS Cupom" + Chr(13)
            SQL = SQL + "  FROM VendaEcfCupom   "
            SQL = SQL + "  WHERE  Registro = " + MSqlStr(TblConsT078("Registro"))
            Set TblConsT078Min = AbreTabela.SqlSELECT(SQL)
            CupomMin = TblConsT078Min("Cupom")
            Set TblConsT078Min = Nothing
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "T078AA"; "|";                                                                                           '01-Tipo
            Print #1, Format(TblConsT078("Data"), "YYYYMMDD"); "|";                                                            '02-DataMovimento
            Print #1, MNull(TblConsT078("ContadorZ")); "|";                                                                    '03-Crz-Posição do Contador de Reinício de Operação
            Print #1, MNull(TblConsT078("ContadorOrdem")); "|";                                                                '04-Coo Redução Z
            Print #1, MNull(TblConsT078("Contador")); "|";                                                                     '05-Cro-Número do Contador de Ordem de Operação do último documento emitido no dia (Número do COO na Redução Z)
            Print #1, Trim(PFormat(TblConsT078("GtFinal"), "9999999999#,##")); "|";                                            '06-GtFinal
            Print #1, Trim(PFormat(TblConsT078("ValorContabil"), "9999999999#,##")); "|";                                      '07-ValorVendaBruta
            Print #1, MNull(CupomMin); "|";                                                                                    '08-Número do primeiro documento fiscal emitido no dia
            Print #1, Trim(PFormat(TblConsT078("GtFinal") - TblConsT078("ValorContabil"), "9999999999#,##")); "|";             '09-Valor do Grande Total inicial
            Print #1, Trim(PFormat(TblConsT078("Cancelado"), "9999999999#,##")); "|";                                          '10-Valor acumulado dos cancelamentos
            Print #1, Trim(PFormat(TblConsT078("Desconto"), "9999999999#,##")); "|"                                            '11-Valor acumulado dos descontos
            '********************************************************************************************************************
            T078AB (TblConsT078("Registro"))
            '********************************************************************************************************************
            T078AC (TblConsT078("Registro"))
            '********************************************************************************************************************
            T078AD (TblConsT078("Registro"))
            '********************************************************************************************************************
            TblConsT078.MoveNext
        Wend
    End If
    Set TblCons078 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T078AB(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T078 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  I.Registro," + Chr(13)
    SQL = SQL + "  I.Produto," + Chr(13)
    SQL = SQL + "  I.Total," + Chr(13)
    SQL = SQL + "  I.Icms," + Chr(13)
    SQL = SQL + "  I.Nome" + Chr(13)
    SQL = SQL + "  FROM VendaEcfItem I" + Chr(13)
    SQL = SQL + "  WHERE I.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "  ORDER BY I.Icms,I.Nome"
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Set TblConsT078 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT078.EOF) Then
        '************************************************************************************************************************
        TblConsT078.MoveFirst
        While Not (TblConsT078.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            If TblConsT078("Icms") = 0 Then Tp = "N0000": TpDes = "Não-incidência – ICMS"
            If TblConsT078("Icms") = 0 And InStr(TblConsT078("Nome"), "ISENTA") <> 0 Then Tp = "I0000": TpDes = "Isento – ICMS"
            If TblConsT078("Icms") = 0 And InStr(TblConsT078("Nome"), "SUBST") <> 0 Then Tp = "F0000": TpDes = "Substituição Tributária"
            If TblConsT078("Icms") <> 0 Then Tp = "T" + PFormat(TblConsT078("Icms") * 100, "####"): TpDes = "Tributado ICMS"
            Print #1, "|";
            Print #1, "T078AB"; "|";                                                                                           '01-Tipo
            Print #1, Tp; "|";                                                                                                 '02-Código do totalizador, conforme Tabela 4.4.6 do EFD-Fiscal
            Print #1, MNull(TblConsT078("Total")); "|";                                                                        '03-Valor acumulado no totalizador, relativo à respectiva Redução Z
            Print #1, "1"; "|";                                                                                                '04-Número do totalizador quando ocorrer mais de uma situação com a mesma carga tributária efetiva
            Print #1, TpDes; "|"                                                                                               '05-Descrição da situação tributária relativa ao totalizador parcial, quando houver mais de um com a mesma carga tributária efetiva
            '********************************************************************************************************************
            TblConsT078.MoveNext
        Wend
    End If
    Set TblCons078 = Nothing
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T078AC(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T078 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  I.Registro," + Chr(13)
    SQL = SQL + "  P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "  SUM(I.Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + "  P.Unidade," + Chr(13)
    SQL = SQL + "  SUM(I.Total) AS Total," + Chr(13)
    SQL = SQL + "  SUM(I.Pis) AS Pis," + Chr(13)
    SQL = SQL + "  SUM(I.Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "  FROM VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "  WHERE I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "  AND   Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "  GROUP BY I.Registro,P.Referencia,P.Unidade" + Chr(13)
    SQL = SQL + "  ORDER BY I.Registro,P.Referencia"
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Set TblConsT078 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT078.EOF) Then
        '************************************************************************************************************************
        TblConsT078.MoveFirst
        While Not (TblConsT078.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T078AC"; "|";                                                                                           '01-Tipo de registro
            Print #1, Trim(TblConsT078("Produto")); "|";                                                                       '02-Código do item (campo 02 do Registro 0200)
            Print #1, Trim(PFormat(TblConsT078("Quantidade"), "99999#,###")); "|";                                             '03-Quantidade do item
            Print #1, TblConsT078("Unidade"); "|";                                                                             '04-Unidade do item (Campo 02 do registro 0190)
            Print #1, Trim(PFormat(TblConsT078("Total"), "9999999999#,##")); "|"; "|";                                         '05-Valor total do item
            Print #1, Trim(PFormat(TblConsT078("Pis"), "9999999999#,##")); "|"; "|";                                           '06-Valor do PIS
            Print #1, Trim(PFormat(TblConsT078("Cofins"), "9999999999#,##")); "|"; "|"                                         '07-Valor da COFINS
            '********************************************************************************************************************
            TblConsT078.MoveNext
        Wend
    End If
    Set TblCons078 = Nothing
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T078AD(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T078 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  V.Registro," + Chr(13)
    SQL = SQL + "  V.Data," + Chr(13)
    SQL = SQL + "  C.CpfCnpj," + Chr(13)
    SQL = SQL + "  C.Situacao," + Chr(13)
    SQL = SQL + "  C.Cupom," + Chr(13)
    SQL = SQL + "  C.Total" + Chr(13)
    SQL = SQL + "  FROM VendaEcf V," + Chr(13)
    SQL = SQL + "       VendaEcfCupom C" + Chr(13)
    SQL = SQL + "  WHERE V.Registro = C.Registro" + Chr(13)
    SQL = SQL + "  AND   V.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "  ORDER BY V.Registro,C.Cupom"
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Set TblConsT078 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT078.EOF) Then
        '************************************************************************************************************************
        TblConsT078.MoveFirst
        While Not (TblConsT078.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T078AD"; "|";                                                                                           '01-Tipo de registro
            Print #1, "2D"; "|";                                                                                               '02-Código do modelo do documento fiscal, conforme a Tabela 4.1.1
            Print #1, TblConsT078("Situacao"); "|";                                                                            '03-Código da situação do documento fiscal, conforme a Tabela 4.1.2
            Print #1, TblConsT078("Cupom"); "|";                                                                               '04-Número do documento fiscal (COO)
            Print #1, Format(TblConsT078("Data"), "YYYYMMDD"); "|";                                                            '05-Data da emissão do documento fiscal
            Print #1, Trim(PFormat(TblConsT078("Total"), "9999999999#,##")); "|"; "|";                                         '06-Valor total do documento fiscal
            Print #1, MNull(TblConsT078("CpfCnpj")); "|";                                                                      '07-CPF ou CNPJ do adquirente
            Print #1, "|";                                                                                                     '08-Nome do adquirente
            Print #1, "|"                                                                                                      '09-Código da observação do lançamento fiscal (campo 02 do Registro T001AL)
            '********************************************************************************************************************
            TblConsT078.MoveNext
        Wend
    End If
    Set TblCons078 = Nothing
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T080()
    '****************************************************************************************************************************
    LblMns = "T080 - Sat ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT V.Ecf" + Chr(13)
    SQL = SQL + " FROM VendaEcf V, LivEcf E" + Chr(13)
    SQL = SQL + " WHERE V.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   E.Ecf = V.Ecf" + Chr(13)
    SQL = SQL + " AND   E.Tipo = '59'" + Chr(13)
    SQL = SQL + " ORDER BY V.Ecf" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT080 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT080.EOF) Then
        '************************************************************************************************************************
        TblConsT080.MoveFirst
        While Not (TblConsT080.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080  "; "|";                                                                                           '01-Tipo
            Print #1, TblConsT080("Ecf"); "|"                                                                                  '02-NumeroEcf
           '********************************************************************************************************************
           T080AA (TblConsT080("Ecf"))
           '********************************************************************************************************************
           TblConsT080.MoveNext
        Wend
    End If
    Set TblCons013 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T080AA(Ecf As String)
    '****************************************************************************************************************************
    LblMns = "T080 - Sat ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "      V.Registro," + Chr(13)
    SQL = SQL + "      V.Data," + Chr(13)
    SQL = SQL + "      C.Situacao," + Chr(13)
    SQL = SQL + "      C.Cupom," + Chr(13)
    SQL = SQL + "      C.Total," + Chr(13)
    SQL = SQL + "      NULL AS Cnpj," + Chr(13)
    SQL = SQL + "      C.CpfCnpj AS Cpf," + Chr(13)
    SQL = SQL + "      N.Chave_Acesso," + Chr(13)
    SQL = SQL + "      NVL(C.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + "      NVL(C.Total,0)-  NVL(C.Desconto,0)+ NVL(C.Acrescimo,0)  AS Mercadoria," + Chr(13)
    SQL = SQL + "      NVL(C.Acrescimo,0) AS Acrescimo" + Chr(13)
    SQL = SQL + " FROM VendaEcf V," + Chr(13)
    SQL = SQL + "      VendaEcfCupom C," + Chr(13)
    SQL = SQL + "      VendaEcfCupomNfCe N" + Chr(13)
    SQL = SQL + " WHERE V.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   V.Registro = N.Registro" + Chr(13)
    SQL = SQL + " AND   N.Cupom = C.Cupom" + Chr(13)
    SQL = SQL + " AND   V.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   V.Ecf = " + MSqlStr(Ecf) + Chr(13)
    SQL = SQL + " ORDER BY V.Data,C.Cupom" + Chr(13)
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Termometro3.Min = 0
    Termometro3.Value = 0
    Termometro3.Max = 100
    Termometro3.Visible = True
    '****************************************************************************************************************************
    Set TblConsT080 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT080.EOF) Then
        TblConsT080.MoveFirst
        Ac = TblConsT080("Registro")
        While Not (TblConsT080.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            If Ac <> TblConsT080("Registro") Then
                T903 Ac
                Ac = TblConsT080("Registro")
            End If
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080AA"; "|";                                                                                           '01-Tipo
            Print #1, Format(TblConsT080("Data"), "YYYYMMDD"); "|";                                                            '02-DataEmissao
            Print #1, TblConsT080("Situacao"); "|";                                                                            '03-Situação
                        '00-Regular
                        '02-Cancelado
            Print #1, TblConsT080("Cupom"); "|";                                                                               '04-NumCupom
            Print #1, Trim(PFormat(TblConsT080("Total"), "9999999999#,##")); "|";                                              '05-ValorTotalCupom
            Print #1, MNull(TblConsT080("Cnpj")); "|";                                                                         '06-CnpjDestinatario
            Print #1, MNull(TblConsT080("Cpf")); "|";                                                                          '07-CpfDestinatario
            Print #1, MNull(TblConsT080("Chave_Acesso")); "|";                                                                 '08-ChaveEletronica
            Print #1, Trim(PFormat(TblConsT080("Desconto"), "9999999999#,##")); "|";                                           '09-ValorTotalDescontos
            Print #1, Trim(PFormat(TblConsT080("Mercadoria"), "9999999999#,##")); "|";                                         '10-ValorTotalMercadorias
            Print #1, Trim(PFormat(TblConsT080("Acrescimo"), "9999999999#,##")); "|"                                           '11-ValorTotalAcrescimos
            '********************************************************************************************************************
            T080AB TblConsT080("Registro"), TblConsT080("Cupom")
            '********************************************************************************************************************
            TblConsT080.MoveNext
        Wend
        '************************************************************************************************************************
        T903 Ac
        '************************************************************************************************************************
    End If
    Set TblConsT080 = Nothing
    '****************************************************************************************************************************
    Termometro3.Value = 100
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Termometro3.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub T080AB(ByVal Registro As String, ByVal Cupom As String)
    '****************************************************************************************************************************
    LblMns = "T080 - Sat ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "      I.Produto," + Chr(13)
    SQL = SQL + "      P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "      SUM(I.Total) AS Total," + Chr(13)
    SQL = SQL + "      I.Cfop" + Chr(13)
    SQL = SQL + " FROM VendaEcfCupomItem I,CadProduto P" + Chr(13)
    SQL = SQL + " WHERE I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Cupom = " + MSqlStr(Cupom) + Chr(13)
    SQL = SQL + " GROUP BY I.Produto,P.Referencia,I.Cfop" + Chr(13)
    SQL = SQL + " ORDER BY P.Referencia" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsT080 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT080.EOF) Then
        TblConsT080.MoveFirst
        While Not (TblConsT080.EOF)
            '********************************************************************************************************************
            If Termometro3.Value = 100 Then Termometro3.Value = 0
            Termometro3.Value = Termometro3.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080AB"; "|";                                                                                           '01-Tipo
            '********************************************************************************************************************
            Print #1, Trim(TblConsT080("Referencia")); "|";                                                                    '02-CodigoProduto
            Print #1, Trim(PFormat(TblConsT080("Total"), "9999999999#,##")); "|";                                              '03-ValorTotalItem
            Print #1, MNull(TblConsT080("Cfop")); "|";                                                                         '04-Cfop
            Print #1, "|";                                                                                                     '05-Observação
            Print #1, "|";                                                                                                     '06-ContaContabil
            Print #1, "0"; "|"                                                                                                 '07-Origem
                        '0-Nacional
                        '1-Estrangeira Distribuidor
                        '2-Importação DIreta
            '********************************************************************************************************************
            T080AC Registro, Cupom, TblConsT080("Produto")
            '********************************************************************************************************************
            TblConsT080.MoveNext
        Wend
    End If
    Set TblConsT080 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T080AC(ByVal Registro As String, ByVal Cupom As String, ByVal Produto As String)
    '****************************************************************************************************************************
    LblMns = "T080 - Sat ...": DoEvents
    '****************************************************************************************************************************
    '********************************************* 02-ICMS **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " MAX(Sequencia) AS Sequencia," + Chr(13)
    SQL = SQL + " DocumentoData," + Chr(13)
    SQL = SQL + " TipoMovimento," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " ProdutoNome," + Chr(13)
    SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " ProdutoUn," + Chr(13)
    SQL = SQL + " SUM(ValorTotal) AS ValorTotal," + Chr(13)
    SQL = SQL + " SUM(Custo)  AS Custo," + Chr(13)
    SQL = SQL + " SUM(ValorMerc) AS ValorMerc," + Chr(13)
    SQL = SQL + " SUM(Desconto) AS Desconto," + Chr(13)
    SQL = SQL + " SUM(DespAces) AS DespAces," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " SUM(BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + " SUM(BaseNaoTributada) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " AliquotaIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " SUM(IsentoIcms) AS IsentoIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasicMs) AS OutrasicMs," + Chr(13)
    SQL = SQL + " SUM(IcmsSt) AS IcmsSt," + Chr(13)
    SQL = SQL + " SUM(ValorIcms) AS ValorIcms," + Chr(13)
    SQL = SQL + " SUM(BaseIcmsSt) AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " AliquotasT," + Chr(13)
    SQL = SQL + " SUM(valorIcmsSt) AS  ValorIcmsSt," + Chr(13)
    SQL = SQL + " CstIpi," + Chr(13)
    SQL = SQL + " SUM(BaseIpi) AS  BaseIpi," + Chr(13)
    SQL = SQL + " SUM(ValorIpi) AS ValorIpi," + Chr(13)
    SQL = SQL + " SUM(ValorNaoTributaDO) AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(PisBase) AS PisBase," + Chr(13)
    SQL = SQL + " SUM(PisBaseNaoTributada) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(PisValorIsento) AS PisValorIsento," + Chr(13)
    SQL = SQL + " SUM(PisValorOutras) AS PisValorOutras," + Chr(13)
    SQL = SQL + " SUM(PisValorNaoTributaDO) AS PisValorNaoTributaDO," + Chr(13)
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " SUM(creditoPis) AS CreditoPis," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " SUM(ValorPis) AS ValorPis," + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS CofinsBase," + Chr(13)
    SQL = SQL + " SUM(CofinsBaseNaoTributada) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(CofinsValorIsento) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + " SUM(CofinsValorOutras) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + " SUM(CofinsValorNaoTributaDO) AS CofinsValorNaoTributaDO," + Chr(13)
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " SUM(CreditoCofins) AS CreditoCofins," + Chr(13)
    SQL = SQL + " AliquotaCofins," + Chr(13)
    SQL = SQL + " SUM(ValorCofins) AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       V.Registro AS Registro," + Chr(13)
    SQL = SQL + "       I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + "       V.Data AS DocumentoData," + Chr(13)
    SQL = SQL + "       V.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS ValorTotal," + Chr(13)
    SQL = SQL + "       I.Total AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc," + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       0 AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Cst," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       DECODE(I.Aliquota,0,0,I.Total) AS BaseIcms," + Chr(13)
    SQL = SQL + "       0 AS BaseNaoTributada," + Chr(13)
    SQL = SQL + "       I.Aliquota AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       0 AS Reducao," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       0 AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       0 AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       0 AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       0 AS BaseIpi," + Chr(13)
    SQL = SQL + "       0 AS ValorIpi," + Chr(13)
    SQL = SQL + "       0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       DECODE(I.AliquotaPis,0,0,I.Total) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoPis,'2',I.Total,0) AS PisValorIsento," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoPis,'3',I.Total,0) AS PisValorOutras," + Chr(13)
    SQL = SQL + "       0 AS PisValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       DECODE(I.AliquotaCofins,0,0,I.Total) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoCofins,'2',I.Total,0) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoCofins,'3',I.Total,0) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + "       0 AS CofinsValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM VendaEcf V," + Chr(13)
    SQL = SQL + "       VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + "       AND   V.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "       AND   I.Produto =  " + MSqlStr(Produto) + Chr(13)
    SQL = SQL + "       AND   I.Cupom =  " + MSqlStr(Cupom) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " DocumentoData," + Chr(13)
    SQL = SQL + " TipoMovimento," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " ProdutoNome," + Chr(13)
    SQL = SQL + " ProdutoUn," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " AliquotasT," + Chr(13)
    SQL = SQL + " CstIpi," + Chr(13)
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " AliquotaCofins" + Chr(13)
    Set TblConsT080AC = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT080AC.EOF) Then
        TblConsT080AC.MoveFirst
        While Not (TblConsT080AC.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080AC"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT080AC("Cst"); "|";                                                                                '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(TblConsT080AC("Reducao"), "9999999999#,##")); "|";                                           '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT080AC("BaseIcms"), "9999999999#,##")); "|";                                          '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT080AC("BaseNaoTributada"), "9999999999#,##")); "|";                                  '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT080AC("AliquotaIcms"), "99#,##")); "|";                                              '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT080AC("ValorIcms"), "9999999999#,##")); "|";                                         '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT080AC("IsentoIcms"), "9999999999#,##")); "|";                                        '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT080AC("OutrasIcms"), "9999999999#,##")); "|";                                        '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT080AC("ValorNaoTributado"), "9999999999#,##")); "|";                                 '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 04-ICMS/ST *******************************************************************
            '********************************************************************************************************************
            
            '********************************************************************************************************************
            '************************************* 06-PIS ***********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080AC"; "|";                                                                                            '01-Tipo
            Print #1, "06"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT080AC("CstPis"); "|";                                                                             '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT080AC("PisBase"), "9999999999#,##")); "|";                                           '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT080AC("PisBaseNaoTributada"), "9999999999#,##")); "|";                               '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT080AC("AliquotaPis"), "99#,##")); "|";                                               '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT080AC("ValorPis"), "9999999999#,##")); "|";                                          '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT080AC("PisValorIsento"), "9999999999#,##")); "|";                                    '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT080AC("PisValorOutras"), "9999999999#,##")); "|";                                    '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT080AC("PisValorNaoTributado"), "9999999999#,##")); "|";                              '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 07-COFINS ********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T080AC"; "|";                                                                                            '01-Tipo
            Print #1, "07"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT080AC("CstCofins"); "|";                                                                          '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT080AC("CofinsBase"), "9999999999#,##")); "|";                                        '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT080AC("CofinsBaseNaoTributada"), "9999999999#,##")); "|";                            '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT080AC("AliquotaCofins"), "99#,##")); "|";                                            '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT080AC("ValorCofins"), "9999999999#,##")); "|";                                       '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT080AC("CofinsValorIsento"), "9999999999#,##")); "|";                                 '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT080AC("CofinsValorOutras"), "9999999999#,##")); "|";                                 '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT080AC("CofinsValorNaoTributado"), "9999999999#,##")); "|";                           '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            TblConsT080AC.MoveNext
        Wend
    End If
    Set TblConsT080AC = Nothing
End Sub
Private Sub T903(ByVal Registro As String)
    '****************************************************************************************************************************
    LblMns = "T903 - Sat ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " V.Data," + Chr(13)
    SQL = SQL + " L.Modelo," + Chr(13)
    SQL = SQL + " L.Serial," + Chr(13)
    SQL = SQL + " MIN(C.Cupom) AS NumCupomInicial," + Chr(13)
    SQL = SQL + " MAX(C.Cupom) AS NumCupomFinal" + Chr(13)
    SQL = SQL + " FROM VendaEcf V,VendaEcfCupom C, LivEcf L" + Chr(13)
    SQL = SQL + " WHERE V.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   V.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + " AND   V.Ecf = L.Ecf" + Chr(13)
    SQL = SQL + " AND   V.Registro = " + MSqlStr(Registro)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " V.Data," + Chr(13)
    SQL = SQL + " L.Modelo," + Chr(13)
    SQL = SQL + " L.Serial" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsT903 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT903.EOF) Then
        '************************************************************************************************************************
        TblConsT903.MoveFirst
        While Not (TblConsT903.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T903"; "|";                                                                                             '01-Tipo
            Print #1, Format(TblConsT903("Data"), "YYYYMMDD"); "|";                                                            '02-DataMovimento
            Print #1, "59"; "|";                                                                                               '03-ModeloDocumento
            Print #1, MNull(TblConsT903("Serial")); "|";                                                                       '04-NumeroSerie
            Print #1, Format(TblConsT903("Data"), "YYYYMMDD"); "|";                                                            '05-DataEmissao
            Print #1, MNull(TblConsT903("NumCupomInicial")); "|";                                                              '06-NumCupomInicial
            Print #1, MNull(TblConsT903("NumCupomFinal")); "|"                                                                 '07-NumCupomFinal
           '********************************************************************************************************************
            T903AA Registro
            '********************************************************************************************************************
           TblConsT903.MoveNext
        Wend
    End If
    Set TblCons013 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T903AA(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T903 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  I.Registro," + Chr(13)
    SQL = SQL + "  I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "  P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "  I.CstPis AS CstPisCofins," + Chr(13)
    SQL = SQL + "  I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "  I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "  SUM(I.Total) AS Total," + Chr(13)
    SQL = SQL + "  SUM(I.PisBase) AS BasePisCofins," + Chr(13)
    SQL = SQL + "  SUM(I.Pis) AS Pis," + Chr(13)
    SQL = SQL + "  SUM(I.Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "  FROM VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "  WHERE I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "  AND   Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "  GROUP BY I.Registro,I.Cfop,P.Referencia,I.CstPis,I.AliquotaPis,I.AliquotaCofins" + Chr(13)
    SQL = SQL + "  ORDER BY I.Registro,I.Cfop,P.Referencia,I.CstPis"
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Set TblConsT903 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT903.EOF) Then
        '************************************************************************************************************************
        TblConsT903.MoveFirst
        While Not (TblConsT903.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T903AA"; "|";                                                                                           '01-Tipo de registro
            Print #1, Trim(TblConsT903("Cfop")); "|";                                                                          '02-Código Fiscal de Operação e Prestação
            Print #1, Trim(PFormat(TblConsT903("Total"), "9999999999#,##")); "|";                                              '03-Valor total dos itens
            Print #1, Trim(MNull(TblConsT903("Produto"))); "|";                                                                '04-Código do item de Produto
            Print #1, Trim(TblConsT903("CstPisCofins")); "|";                                                                  '05-Código da Situação Tributária referente ao PIS/PASEP
            Print #1, Trim(PFormat(TblConsT903("BasePisCofins"), "9999999999#,##")); "|";                                      '06-Valor da base de cálculo do PIS/PASEP
            Print #1, Trim(PFormat(TblConsT903("AliquotaPis"), "99#,##")); "|";                                                '07-Alíquota do PIS/PASEP (em percentual)
            Print #1, Trim(PFormat(TblConsT903("Pis"), "9999999999#,##")); "|";                                                '08-Valor do PIS/PASEP
            Print #1, Trim(TblConsT903("CstPisCofins")); "|";                                                                  '09-Código da Situação Tributária referente a COFINS
            Print #1, Trim(PFormat(TblConsT903("BasePisCofins"), "9999999999#,##")); "|";                                      '10-Valor da base de cálculo da COFINS
            Print #1, Trim(PFormat(TblConsT903("AliquotaCofins"), "99#,##")); "|";                                             '11-Alíquota da COFINS (em percentual)
            Print #1, Trim(PFormat(TblConsT903("Cofins"), "9999999999#,##")); "|";                                             '12-Valor da COFINS
            Print #1, "|"                                                                                                      '13-Código da conta analítica contábil debitada/creditada
            '********************************************************************************************************************
            TblConsT903.MoveNext
        Wend
    End If
    Set TblCons903 = Nothing
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T906()
    '****************************************************************************************************************************
    LblMns = "T906 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  V.Registro," + Chr(13)
    SQL = SQL + "  V.Data," + Chr(13)
    SQL = SQL + "  L.Modelo," + Chr(13)
    SQL = SQL + "  L.Fabricante," + Chr(13)
    SQL = SQL + "  L.Serial," + Chr(13)
    SQL = SQL + "  V.Contador," + Chr(13)
    SQL = SQL + "  V.ContadorZ," + Chr(13)
    SQL = SQL + "  V.ContadorOrdem," + Chr(13)
    SQL = SQL + "  V.GtFinal," + Chr(13)
    SQL = SQL + "  V.ValorContabil" + Chr(13)
    SQL = SQL + "  FROM VendaEcf V, LivEcf L" + Chr(13)
    SQL = SQL + "  WHERE  V.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "  AND   V.Ecf = L.Ecf" + Chr(13)
    SQL = SQL + "  AND   V.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "  AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   L.Tipo = '2D'" + Chr(13)
    SQL = SQL + "  ORDER BY" + Chr(13)
    SQL = SQL + "  V.Ecf," + Chr(13)
    SQL = SQL + "  V.Data," + Chr(13)
    SQL = SQL + "  L.Modelo," + Chr(13)
    SQL = SQL + "  L.Serial" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsT906 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT906.EOF) Then
        '************************************************************************************************************************
        TblConsT906.MoveFirst
        While Not (TblConsT906.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906  "; "|";                                                                                           '01-Tipo
            Print #1, Format(TblConsT906("Data"), "YYYYMMDD"); "|";                                                            '02-DataMovimento
            Print #1, MNull(TblConsT906("Modelo")); "|";                                                                       '03-ModeloDocumento
            Print #1, MNull(TblConsT906("Fabricante")); "|";                                                                   '04-MarcaEcf
            Print #1, MNull(TblConsT906("Serial")); "|";                                                                       '05-NumeroSerie
            Print #1, Format(TblConsT906("Data"), "YYYYMMDD"); "|";                                                            '06-DataEmissao
            Print #1, MNull(TblConsT906("Contador")); "|";                                                                     '07-Cro
            Print #1, MNull(TblConsT906("ContadorZ")); "|";                                                                    '08-Crz
            Print #1, MNull(TblConsT906("ContadorOrdem")); "|";                                                                '09-Coo Redução Z
            Print #1, Trim(PFormat(TblConsT906("GtFinal"), "9999999999#,##")); "|";                                            '10-GtFinal
            Print #1, Trim(PFormat(TblConsT906("ValorContabil"), "9999999999#,##")); "|"                                       '11-ValorVendaBruta
            '********************************************************************************************************************
            T906AA (TblConsT906("Registro"))
            '********************************************************************************************************************
            TblConsT906.MoveNext
        Wend
    End If
    Set TblCons906 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub T906AA(Registro As String)
    '****************************************************************************************************************************
    LblMns = "T906 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "      V.Registro," + Chr(13)
    SQL = SQL + "      V.Data," + Chr(13)
    SQL = SQL + "      C.Situacao," + Chr(13)
    SQL = SQL + "      C.Cupom," + Chr(13)
    SQL = SQL + "      C.Total," + Chr(13)
    SQL = SQL + "      NULL AS Cnpj," + Chr(13)
    SQL = SQL + "      C.CpfCnpj AS Cpf," + Chr(13)
    SQL = SQL + "      NULL AS Chave_Acesso," + Chr(13)
    SQL = SQL + "      NVL(C.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + "      NVL(C.Total,0)-  NVL(C.Desconto,0)+ NVL(C.Acrescimo,0)  AS Mercadoria," + Chr(13)
    SQL = SQL + "      NVL(C.Acrescimo,0) AS Acrescimo" + Chr(13)
    SQL = SQL + " FROM VendaEcf V," + Chr(13)
    SQL = SQL + "      VendaEcfCupom C"
    SQL = SQL + " WHERE V.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   V.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " ORDER BY V.Data,C.Cupom" + Chr(13)
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Termometro3.Min = 0
    Termometro3.Value = 0
    Termometro3.Max = 100
    Termometro3.Visible = True
    '****************************************************************************************************************************
    Set TblConsT906 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT906.EOF) Then
        TblConsT906.MoveFirst
        While Not (TblConsT906.EOF)
            '********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906AA"; "|";                                                                                           '01-Tipo
            Print #1, Format(TblConsT906("Data"), "YYYYMMDD"); "|";                                                            '02-DataEmissao
            Print #1, TblConsT906("Situacao"); "|";                                                                            '03-Situação
                        '00-Regular
                        '02-Cancelado
            Print #1, TblConsT906("Cupom"); "|";                                                                               '04-NumCupom
            Print #1, Trim(PFormat(TblConsT906("Total"), "9999999999#,##")); "|";                                              '05-ValorTotalCupom
            Print #1, MNull(TblConsT906("Cnpj")); "|";                                                                         '06-CnpjDestinatario
            Print #1, MNull(TblConsT906("Cpf")); "|";                                                                          '07-CpfDestinatario
            Print #1, MNull(TblConsT906("Chave_Acesso")); "|";                                                                 '08-ChaveEletronica
            Print #1, Trim(PFormat(TblConsT906("Desconto"), "9999999999#,##")); "|";                                           '09-ValorTotalDescontos
            Print #1, Trim(PFormat(TblConsT906("Mercadoria"), "9999999999#,##")); "|";                                         '10-ValorTotalMercadorias
            Print #1, Trim(PFormat(TblConsT906("Acrescimo"), "9999999999#,##")); "|"                                           '11-ValorTotalAcrescimos
            '********************************************************************************************************************
            T906AB TblConsT906("Registro"), TblConsT906("Cupom")
            '********************************************************************************************************************
            TblConsT906.MoveNext
        Wend
    End If
    Set TblConsT906 = Nothing
    '****************************************************************************************************************************
    Termometro3.Value = 100
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Termometro3.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub T906AB(ByVal Registro As String, ByVal Cupom As String)
    '****************************************************************************************************************************
    LblMns = "T906 - Ecf ...": DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "      I.Produto," + Chr(13)
    SQL = SQL + "      P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "      SUM(I.Total) AS Total," + Chr(13)
    SQL = SQL + "      I.Cfop" + Chr(13)
    SQL = SQL + " FROM VendaEcfCupomItem I,CadProduto P" + Chr(13)
    SQL = SQL + " WHERE I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Cupom = " + MSqlStr(Cupom) + Chr(13)
    SQL = SQL + " GROUP BY I.Produto,P.Referencia,I.Cfop" + Chr(13)
    SQL = SQL + " ORDER BY P.Referencia" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsT906 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT906.EOF) Then
        TblConsT906.MoveFirst
        While Not (TblConsT906.EOF)
            '********************************************************************************************************************
            If Termometro3.Value = 100 Then Termometro3.Value = 0
            Termometro3.Value = Termometro3.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906AB"; "|";                                                                                           '01-Tipo
            '********************************************************************************************************************
            Print #1, Trim(TblConsT906("Referencia")); "|";                                                                    '02-CodigoProduto
            Print #1, Trim(PFormat(TblConsT906("Total"), "9999999999#,##")); "|";                                              '03-ValorTotalItem
            Print #1, MNull(TblConsT906("Cfop")); "|";                                                                         '04-Cfop
            Print #1, "|";                                                                                                     '05-Observação
            Print #1, "|";                                                                                                     '06-ContaContabil
            Print #1, "0"; "|"                                                                                                 '07-Origem
                        '0-Nacional
                        '1-Estrangeira Distribuidor
                        '2-Importação DIreta
            '********************************************************************************************************************
            T906AC Registro, Cupom, TblConsT906("Produto")
            '********************************************************************************************************************
            TblConsT906.MoveNext
        Wend
    End If
    Set TblConsT906 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub T906AC(ByVal Registro As String, ByVal Cupom As String, ByVal Produto As String)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* 02-ICMS **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " MAX(Sequencia) AS Sequencia," + Chr(13)
    SQL = SQL + " DocumentoData," + Chr(13)
    SQL = SQL + " TipoMovimento," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " ProdutoNome," + Chr(13)
    SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " ProdutoUn," + Chr(13)
    SQL = SQL + " SUM(ValorTotal) AS ValorTotal," + Chr(13)
    SQL = SQL + " SUM(Custo)  AS Custo," + Chr(13)
    SQL = SQL + " SUM(ValorMerc) AS ValorMerc," + Chr(13)
    SQL = SQL + " SUM(Desconto) AS Desconto," + Chr(13)
    SQL = SQL + " SUM(DespAces) AS DespAces," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " SUM(BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + " SUM(BaseNaoTributada) AS BaseNaoTributada," + Chr(13)
    SQL = SQL + " AliquotaIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " SUM(IsentoIcms) AS IsentoIcms," + Chr(13)
    SQL = SQL + " SUM(OutrasicMs) AS OutrasicMs," + Chr(13)
    SQL = SQL + " SUM(IcmsSt) AS IcmsSt," + Chr(13)
    SQL = SQL + " SUM(ValorIcms) AS ValorIcms," + Chr(13)
    SQL = SQL + " SUM(BaseIcmsSt) AS BaseIcmsSt," + Chr(13)
    SQL = SQL + " AliquotasT," + Chr(13)
    SQL = SQL + " SUM(valorIcmsSt) AS  ValorIcmsSt," + Chr(13)
    SQL = SQL + " CstIpi," + Chr(13)
    SQL = SQL + " SUM(BaseIpi) AS  BaseIpi," + Chr(13)
    SQL = SQL + " SUM(ValorIpi) AS ValorIpi," + Chr(13)
    SQL = SQL + " SUM(ValorNaoTributaDO) AS ValorNaoTributado," + Chr(13)
    SQL = SQL + " SUM(PisBase) AS PisBase," + Chr(13)
    SQL = SQL + " SUM(PisBaseNaoTributada) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(PisValorIsento) AS PisValorIsento," + Chr(13)
    SQL = SQL + " SUM(PisValorOutras) AS PisValorOutras," + Chr(13)
    SQL = SQL + " SUM(PisValorNaoTributaDO) AS PisValorNaoTributaDO," + Chr(13)
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " SUM(creditoPis) AS CreditoPis," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " SUM(ValorPis) AS ValorPis," + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS CofinsBase," + Chr(13)
    SQL = SQL + " SUM(CofinsBaseNaoTributada) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + " SUM(CofinsValorIsento) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + " SUM(CofinsValorOutras) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + " SUM(CofinsValorNaoTributaDO) AS CofinsValorNaoTributaDO," + Chr(13)
    SQL = SQL + " SUM(CstCofins) AS CstCofins," + Chr(13)
    SQL = SQL + " SUM(CreditoCofins) AS CreditoCofins," + Chr(13)
    SQL = SQL + " AliquotaCofins," + Chr(13)
    SQL = SQL + " SUM(ValorCofins) AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
    SQL = SQL + "       V.Registro AS Registro," + Chr(13)
    SQL = SQL + "       I.Sequencia AS Sequencia," + Chr(13)
    SQL = SQL + "       V.Data AS DocumentoData," + Chr(13)
    SQL = SQL + "       V.TipoMovimento AS TipoMovimento," + Chr(13)
    SQL = SQL + "       I.Produto AS Produto," + Chr(13)
    SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
    SQL = SQL + "       I.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + "       P.Unidade AS ProdutoUn," + Chr(13)
    SQL = SQL + "       I.Total AS ValorTotal," + Chr(13)
    SQL = SQL + "       I.Total AS Custo," + Chr(13)
    SQL = SQL + "       NVL(I.Total,0) AS ValorMerc," + Chr(13)
    SQL = SQL + "       I.Desconto AS Desconto," + Chr(13)
    SQL = SQL + "       0 AS DespAces," + Chr(13)
    SQL = SQL + "       I.Cst AS Cst," + Chr(13)
    SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
    SQL = SQL + "       DECODE(I.Aliquota,0,0,I.Total) AS BaseIcms," + Chr(13)
    SQL = SQL + "       0 AS BaseNaoTributada," + Chr(13)
    SQL = SQL + "       I.Aliquota AS AliquotaIcms," + Chr(13)
    SQL = SQL + "       0 AS Reducao," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'IS',I.Total,0) AS IsentoIcms," + Chr(13)
    SQL = SQL + "       DECODE (L.Tipo,'OU',I.Total,0) AS OutrasIcms," + Chr(13)
    SQL = SQL + "       0 AS IcmsSt," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS ValorIcms," + Chr(13)
    SQL = SQL + "       0 AS BaseIcmsSt," + Chr(13)
    SQL = SQL + "       0 AS AliquotaSt," + Chr(13)
    SQL = SQL + "       0 AS ValorIcmsSt," + Chr(13)
    SQL = SQL + "       I.CstIpi," + Chr(13)
    SQL = SQL + "       0 AS BaseIpi," + Chr(13)
    SQL = SQL + "       0 AS ValorIpi," + Chr(13)
    SQL = SQL + "       0 AS ValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
    SQL = SQL + "       DECODE(I.AliquotaPis,0,0,I.Total) AS PisBaseNaoTributada," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoPis,'2',I.Total,0) AS PisValorIsento," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoPis,'3',I.Total,0) AS PisValorOutras," + Chr(13)
    SQL = SQL + "       0 AS PisValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
    SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
    SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
    SQL = SQL + "       DECODE(I.AliquotaCofins,0,0,I.Total) AS CofinsBaseNaoTributada," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoCofins,'2',I.Total,0) AS CofinsValorIsento," + Chr(13)
    SQL = SQL + "       DECODE (P.CreditoCofins,'3',I.Total,0) AS CofinsValorOutras," + Chr(13)
    SQL = SQL + "       0 AS CofinsValorNaoTributado," + Chr(13)
    SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
    SQL = SQL + "       NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
    SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
    SQL = SQL + "       I.Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM VendaEcf V," + Chr(13)
    SQL = SQL + "       VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + "       LivSTributaria L," + Chr(13)
    SQL = SQL + "       CadTipoMovimento T," + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Situacao = L.Codigo" + Chr(13)
    SQL = SQL + "       AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "       AND   I.Quantidade > 0" + Chr(13)
    SQL = SQL + "       AND   V.Registro =  " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "       AND   I.Produto =  " + MSqlStr(Produto) + Chr(13)
    SQL = SQL + "       AND   I.Cupom =  " + MSqlStr(Cupom) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " DocumentoData," + Chr(13)
    SQL = SQL + " TipoMovimento," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " ProdutoNome," + Chr(13)
    SQL = SQL + " ProdutoUn," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " AliquotaIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " AliquotasT," + Chr(13)
    SQL = SQL + " CstIpi," + Chr(13)
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " AliquotaPis," + Chr(13)
    SQL = SQL + " AliquotaCofins" + Chr(13)
    Set TblConsT906AC = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsT906AC.EOF) Then
        TblConsT906AC.MoveFirst
        While Not (TblConsT906AC.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906AC"; "|";                                                                                             '01-Tipo
            Print #1, "02"; "|";                                                                                                 '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT906AC("Cst"); "|";                                                                                '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(TblConsT906AC("Reducao"), "9999999999#,##")); "|";                                           '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT906AC("BaseIcms"), "9999999999#,##")); "|";                                          '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT906AC("BaseNaoTributada"), "9999999999#,##")); "|";                                  '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT906AC("AliquotaIcms"), "99#,##")); "|";                                              '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT906AC("ValorIcms"), "9999999999#,##")); "|";                                         '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT906AC("IsentoIcms"), "9999999999#,##")); "|";                                        '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT906AC("OutrasIcms"), "9999999999#,##")); "|";                                        '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT906AC("ValorNaoTributado"), "9999999999#,##")); "|";                                 '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 04-ICMS/ST *******************************************************************
            '********************************************************************************************************************
            
            '********************************************************************************************************************
            '************************************* 06-PIS ***********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906AC"; "|";                                                                                            '01-Tipo
            Print #1, "06"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT906AC("CstPis"); "|";                                                                             '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT906AC("PisBase"), "9999999999#,##")); "|";                                           '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT906AC("PisBaseNaoTributada"), "9999999999#,##")); "|";                               '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT906AC("AliquotaPis"), "99#,##")); "|";                                               '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT906AC("ValorPis"), "9999999999#,##")); "|";                                          '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT906AC("PisValorIsento"), "9999999999#,##")); "|";                                    '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT906AC("PisValorOutras"), "9999999999#,##")); "|";                                    '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT906AC("PisValorNaoTributado"), "9999999999#,##")); "|";                              '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            '********************************************************************************************************************
            '************************************* 07-COFINS ********************************************************************
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "T906AC"; "|";                                                                                            '01-Tipo
            Print #1, "07"; "|";                                                                                                '02-Codigo Tributo
                    '01-ISSQN
                    '02-ICMS
                    '03-ICMS COMPLEMENTAR
                    '04-ICMS/ST
                    '05-IPI
                    '06-PIS
                    '07-COFINS
                    '08-PIS/ST
                    '09-COFINS/ST
                    '10-PIS RETENCAO
                    '11-COFINS RETENCAO
                    '12-IR
                    '13-PREVIDENCIA
                    '14-PIS IMPORTACAO
                    '15-COFINS IMPORTACAO
                    '16-ISSQN RETIDO
                    '17-ICMS ANTECIPADO
                    '18-CSLL"
            Print #1, TblConsT906AC("CstCofins"); "|";                                                                          '03-Cst
            Print #1, "|";                                                                                                      '04-Modalidade
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '05-Mva
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '06-Redução Base de Calculo (%)
            Print #1, Trim(PFormat(TblConsT906AC("CofinsBase"), "9999999999#,##")); "|";                                        '07-Valor Base Calculo
            Print #1, Trim(PFormat(0, "99999#,###")); "|";                                                                      '08-Quant.Base de Calculo
            Print #1, Trim(PFormat(TblConsT906AC("CofinsBaseNaoTributada"), "9999999999#,##")); "|";                            '09-Valor Não Tributado
            Print #1, Trim(PFormat(TblConsT906AC("AliquotaCofins"), "99#,##")); "|";                                            '10-Aliquota
            Print #1, Trim(PFormat(0, "99999#,##")); "|";                                                                       '11-Qtd.Aliquota
            Print #1, Trim(PFormat(TblConsT906AC("ValorCofins"), "9999999999#,##")); "|";                                       '12-Valor Imposto
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '13-Valor Pauta"
            Print #1, "|";                                                                                                      '14-Cod.Enquadramento IPI
            Print #1, Trim(PFormat(TblConsT906AC("CofinsValorIsento"), "9999999999#,##")); "|";                                 '15-Valor Isento
            Print #1, Trim(PFormat(TblConsT906AC("CofinsValorOutras"), "9999999999#,##")); "|";                                 '16-Valor Outros
            Print #1, Trim(PFormat(TblConsT906AC("CofinsValorNaoTributado"), "9999999999#,##")); "|";                           '17-Valor Não Tributado
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '18-Base Calculo Icms Unidade Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                  '19-Valor Icms Unidade Fiscal
            Print #1, "|";                                                                                                      '20-Codigo Antecipação
            Print #1, "|"                                                                                                       '21-Motivo Desoneração
                    '0-Interno
                    '1-Importação
            TblConsT906AC.MoveNext
        Wend
    End If
    Set TblConsT906AC = Nothing
End Sub
Private Sub DispTxt()
    '****************************************************************************************************************************
    LblMns = "Sucesso ...": DoEvents
    '****************************************************************************************************************************
    RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
End Sub
Public Function MDecode(ByVal Cpo As Variant, ByVal CpoIgual As Variant, ByVal RetornoIgual As String, ByVal RetornoContrario As String) As Variant
    If UCase(Cpo) = "NULL" Then Cpo = ""
    If UCase(CpoIgual) = "NULL" Then CpoIgual = ""
    If UCase(RetornoContrario) = "NULL" Then RetornoContrario = ""
    If MNull(Cpo) = MNull(CpoIgual) Then
       MDecode = RetornoIgual
    Else
       MDecode = RetornoContrario
    End If
End Function
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

