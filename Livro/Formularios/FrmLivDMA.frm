VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivDMA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Declaração e Apuração Mensal do ICMS."
   ClientHeight    =   6255
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11355
   BeginProperty Font 
      Name            =   "Arial Narrow"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivDMA.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleMode       =   0  'User
   ScaleWidth      =   16068.79
   Begin VB.CheckBox ChkBaixa 
      Caption         =   "Check1"
      CausesValidation=   0   'False
      Height          =   220
      Left            =   233
      TabIndex        =   16
      ToolTipText     =   "Mais Detalhes ler Registro Tipo 01 leiaute DMA."
      Top             =   3120
      Width           =   255
   End
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8400
         TabIndex        =   18
         Top             =   5590
         Width           =   385
      End
      Begin VB.TextBox TxtCaminho 
         Height          =   330
         Left            =   3480
         TabIndex        =   11
         Top             =   5560
         Width           =   4770
      End
      Begin VB.ListBox ListaEmpresaSelecionado 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   900
         Left            =   4440
         Sorted          =   -1  'True
         TabIndex        =   9
         Top             =   3480
         Width           =   6480
      End
      Begin VB.CommandButton CmdTodosEmpresa 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   7320
         Picture         =   "FrmLivDMA.frx":0C42
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   2640
         Width           =   350
      End
      Begin VB.CommandButton CmdNenhumEmpresa 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   7680
         Picture         =   "FrmLivDMA.frx":0E0C
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   2640
         Width           =   350
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1740
         Left            =   4440
         Sorted          =   -1  'True
         TabIndex        =   5
         Top             =   600
         Width           =   6480
      End
      Begin VB.PictureBox Picture1 
         Height          =   2295
         Left            =   240
         Picture         =   "FrmLivDMA.frx":0FD6
         ScaleHeight     =   2235
         ScaleWidth      =   3555
         TabIndex        =   2
         Top             =   480
         Width           =   3615
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   9120
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   5400
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDMA.frx":53D7
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   360
         Top             =   5040
         Visible         =   0   'False
         Width           =   10740
         _ExtentX        =   18944
         _ExtentY        =   503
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
         FillColor       =   192
         Picture         =   "FrmLivDMA.frx":56F1
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   720
         TabIndex        =   12
         ToolTipText     =   "Gravar"
         Top             =   5400
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDMA.frx":570D
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   600
         Left            =   240
         TabIndex        =   13
         ToolTipText     =   "Gerar Arquivo"
         Top             =   5400
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDMA.frx":5A27
      End
      Begin VB.Frame Frame2 
         Height          =   3255
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   3855
         Begin VB.CheckBox ChkRet 
            Caption         =   "Check1"
            CausesValidation=   0   'False
            Height          =   225
            Left            =   120
            TabIndex        =   14
            ToolTipText     =   "Mais Detalhes ler Registro Tipo 01 leiaute DMA."
            Top             =   2640
            Width           =   255
         End
         Begin VB.Label Label3 
            Caption         =   "Arquivo de Baixa"
            Height          =   255
            Left            =   360
            TabIndex        =   17
            Top             =   2880
            Width           =   3015
         End
         Begin VB.Label Label2 
            Caption         =   "Arquivo de Retificação"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   15
            Top             =   2640
            Width           =   1575
         End
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Camiho do Arquivo :"
         Height          =   210
         Left            =   2160
         TabIndex        =   10
         Top             =   5565
         Width           =   1455
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "SELECIONADAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   4440
         TabIndex        =   8
         Top             =   3240
         Width           =   6480
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   4440
         TabIndex        =   4
         Top             =   360
         Width           =   6480
      End
   End
End
Attribute VB_Name = "FrmLivDMA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMinSql As String
Dim DatMaxSql As String
Dim DatProxSql As String
Dim Titulo As String
Dim Msg As String
Dim AtImob As Double
Dim AqMat As Double
Dim Verifica As Integer
Dim TblConsCad As Recordset
Dim TblCons As Recordset
Private Sub Form_Load()
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    Titulo = Me.Caption
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    DatMinSql = MascRetSql
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    DatMaxSql = MascRetSql
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE  Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    If Dir("F:\DMA", vbDirectory) = "" Then
        MkDir "F:\DMA"
    End If
    TxtCaminho = "F:\DMA\"
    CaminhoGeraTxt = ""
    '****************************************************************************************************************************
    CmdFiltrar.Width = 2000
    CmdFiltrar.Left = 400
    CmdFiltrar.Top = 5500
    CmdImpOk.Width = 2000
    CmdImpOk.Left = 400
    CmdImpOk.Top = 5500
    CmdImpCancel.Width = 2000
    CmdImpCancel.Left = 9150
    CmdImpCancel.Top = 5500
    '****************************************************************************************************************************
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = True
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub TxtCaminho_GotFocus()
    TxtCaminho = UCase(TxtCaminho)
    TxtCaminho.SelStart = 0
    TxtCaminho.SelLength = Len(TxtCaminho)
    TxtCaminho.BackColor = &H80000016
End Sub
Private Sub TxtCaminho_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaminho_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaminho_LostFocus()
    TxtCaminho.BackColor = &H80000005
    Arq = TxtCaminho + "DMA.TXT"
    Open Arq For Output As #1
    Print #1, TxtCaminho
    Close #1
End Sub
Private Sub Gerar()
    '****************************************************************************************************************************
    Verifica = 1
    Arq = TxtCaminho + "adma" + ".txt"
    Open Arq For Output As #1
    '********************************************* REGISTRO TIPO 00 *************************************************************
    Tipo00
    '********************************************* REGISTRO TIPO 01 *************************************************************
    Tipo01
    '**************************************** REGISTRO TIPO 08 ENTRADAS UF ******************************************************
    Tipo08
    '***************************************** REGISTRO TIPO 09 SAIDAS UF *******************************************************
    Tipo09
    '*********************************** REGISTRO TIPO 10 ENTRADAS POR OPERAÇÃO *************************************************
    Tipo10
    '************************************ REGISTRO TIPO 11 SAIDAS POR OPERAÇÃO **************************************************
    Tipo11
    '***************************** REGISTRO TIPO 13 TOTALIZADOR POR COLUNA ENTRADA/SAIDA ****************************************
    Tipo13
    '************************************** REGISTRO TIPO 14 APURAÇÃO DE IMPOSTO ************************************************
    Tipo14
    '************************************** REGISTRO TIPO 15 APURAÇÃO DE IMPOSTO ************************************************
    Tipo15
    '**************************** REGISTRO TIPO 16 ICMS ST, IMPORT, DIFER, IMP RECOLHIDO ****************************************
    Tipo16
    '********************************* REGISTRO TIPO 17 INFORMAÇÕES COMPLEMENTARES **********************************************
    Tipo17
    '****************************************** DADOS DO VALOR DE COMPRA ********************************************************
    Tipo18
    '******************************* DADOS DO CRÉDITO FISCAL ACUMULADO NA EXPORTAÇÃO ********************************************
    Tipo19
    '************** CRÉDITO FISCAL ACUMULADO REF. A DIFERIMENTO, ISENÇÃO, REDUÇÃO BASE DE CÁLCULO E OUTROS MOTIVOS **************
    Tipo20
    '********************************** IDENTIFICAÇÃO DO RESPONSAVEL PELA DECLARAÇÃO ********************************************
    Tipo21
    '********************************** IDENTIFICAÇÃO DO RESPONSAVEL PELA DECLARAÇÃO ********************************************
    Tipo22
    '******************************* ENTRADAS DO ESTADO NÃO INCIDENCIA DE ICMS CFOP 1.99 ****************************************
    Tipo40
    '*********************** ENTRADAS DO ESTADO OUTRAS OPERAÇÕES DEDUTÍVEIS DE ICMS CFOP 1.99 ***********************************
    Tipo48
    '******************************* ENTRADAS DO ESTADO NÃO DEDUTIVEL DE ICMS CFOP 1.99 *****************************************
    Tipo49
    '*********************** ENTRADAS FORA ESTADO OUTRAS OPERAÇÕES DEDUTÍVEIS DE ICMS CFOP 2.99 *********************************
    Tipo58
    '***************************** ENTRADAS FORA ESTADO NÃO DEDUTIVEL DE ICMS CFOP 2.99 *****************************************
    Tipo59
    '***************************** SAIDAS FORA ESTADO NÃO INCIDENCIA DE ICMS CFOP 5.99 ******************************************
    Tipo66
    '********************************************** FIM DO ARQUIVO **************************************************************
    Tipo99
    '****************************************************************************************************************************
    Close
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = True
    If Verifica = 0 Then
        RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    Else
        Kill (Arq)
    End If
End Sub
Private Sub Tipo00()
    Verifica = 0
    SQL = "SELECT (REPLACE(REPLACE(CpfDiretor,'.',''),'-','')) AS CPF, " + Chr(13)
    SQL = SQL + " Contabilista AS Nome " + Chr(13)
    SQL = SQL + " FROM ContContador " + Chr(13)
    SQL = SQL + " WHERE CpfDiretor IS NOT NULL" + Chr(13)
    SQL = SQL + " GROUP BY CpfDiretor, Contabilista " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not TblCons.EOF Then
        Print #1, "00";                                                     '1,2 Tipo do Registro
        Print #1, Left("DMA" + Space(5), 5);                                '3,7 Identificação do arquivo
        Print #1, "O";                                                      '8 Informação padrão fixa
        Print #1, Left(TblCons("CPF") + Space(11), 11);                     '9,19 Número do CPF do responsável
        Print #1, Left(TblCons("Nome") + Space(35), 35);                    '20,54 Nome do responsável pela declaração
        Print #1, "2010";                                                   '55,58 Ano do layout
        Print #1, Space(42)                                                 'Finalizando linha
    Else
         Msg = "Inconsistência no cadastro do contador! Verifique os campos CPF e Nome, e gere novamente. "
         MsgBox Msg, vbInformation, Atenção
         Verifica = 1
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
End Sub
Private Sub Tipo01()

    SQL = " SELECT (REPLACE(REPLACE(A.IE,'.',''),'-','')) AS InscEst, " + Chr(13)
    SQL = SQL + " A.Nome AS Nome, " + Chr(13)
    SQL = SQL + " A.CNAE AS Cnae, " + Chr(13)
    SQL = SQL + " C.Codigo AS CodMunicipio " + Chr(13)
    SQL = SQL + " FROM Cadempresa A, Cep B, Cadmunicipio C " + Chr(13)
    SQL = SQL + " WHERE A.Codigo IN (" + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + ")" + Chr(13)
    SQL = SQL + " AND A.Cep = B.Codigo " + Chr(13)
    SQL = SQL + " AND B.Nome = C.Nome " + Chr(13)
    Set TblConsCad = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not TblConsCad.EOF Then
            Print #1, "01";                                                           '1,2 Tipo do Registro
            Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
            Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
            Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
            If ChkRet.Value = 1 Then
                Print #1, "S";                                                        '18,18 Informação se a declaração é uma retificação de outra declaração já prestada
            Else
                Print #1, "N";                                                        '18,18Informação se a declaração é uma retificação de outra declaração já prestada
            End If
            If ChkBaixa.Value = 1 Then
                Print #1, "S";                                                        '19,19 Informação se a declaração é por motivo de baixa da empresa
            Else
                Print #1, "N";                                                        '19,19 Informação se a declaração é por motivo de baixa da empresa
            End If
            Print #1, "N";                                                            '20,20 Informação se o contribuinte possui Inscrição Única, se possuiu código de atividade referente a transporte, ou  se tem Regime Especial de Escrituração Centralizada
            Print #1, "N";                                                            '21,21 Informação se a declaração é por motivo de mudança de condição da empresa
            Print #1, Format(TblWorkEmp("Data"), "DDMMYYYY");                         '22,29 Data de encerramento do balanço
            Print #1, Left(TblConsCad("Nome") + Space(50), 50);                       '30,79 Nome do responsável pela declaração
            Print #1, Right(TblConsCad("CodMunicipio"), 5);                           '80,84 Código de município
            Print #1, TblConsCad("Cnae");                                             '85,91 Código de Atividade Econômica
            Print #1, "00";                                                           '92,93 Valor Fixo
            Print #1, "N"                                                             '94,94 Informação se a DMA é uma consolidação de períodos
    '****************************************************************************************************************************
    Else
        Msg = "Verifique no Cadastro de Empresa os campos: " & vbCr & "   -Inscrição Estadual, " & vbCr & "   -Nome, " & vbCr & "   -CNAE. " & vbCr & ""
        MsgBox Msg, vbInformation, Atenção
    End If
End Sub
Private Sub Tipo08()
    ContabilTot = 0
    BaseCalculoTot = 0
    OutrasTot = 0
    STPet = 0
    STTot = 0
        
    SQL = " SELECT UF " + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(ValorContabil), 2) AS Contabil" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(icmsst),2) AS ST" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivEntradaDma" + Chr(13)
    SQL = SQL + " WHERE UF <> 'BA'" + Chr(13)
    SQL = SQL + " AND Cfop > " + MSqlStr(2000) + Chr(13)
    SQL = SQL + " AND Cfop NOT IN ('2933', '2652')" + Chr(13)
    SQL = SQL + " GROUP BY UF" + Chr(13)
    SQL = SQL + " ORDER BY UF" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not TblCons.EOF Then
        TblCons.MoveFirst
       While Not TblCons.EOF
            Print #1, "08";                                                           '1,2 Tipo do Registro
            Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
            Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
            Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
            Print #1, TblCons("UF");                                                  '18,19 Sigla da Unidade da Federação
            Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '20,31 Valor Contábil de entradas
            ContabilTot = ContabilTot + TblCons("Contabil") * 100
            Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '32,43 Valor Base de Cálculo de entradas
            BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
            Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '44,55 Valor outras de entradas
            OutrasTot = OutrasTot + TblCons("Outras") * 100
            Print #1, Space(12);                                                      '56,67 Valor ICMS cobrado por substituição tributária petróleo energia elétrica
            Print #1, Trim(PFormat(TblCons("ST") * 100, "############"));             '68,79 Valor ICMS cobrado por substituição tributária outros produtos de entradas
            STTot = STTot + TblCons("ST") * 100
            Print #1, Space(22)                                                       'Finalizando linha
            TblCons.MoveNext
       Wend
    End If
    '*********************************************** Linha Totalizadora *************************************************************
    If TblCons.EOF Then
           Print #1, "08";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "ZZ";                                                           '18,19 Informa linha total Sigla da Unidade da Federação
           Print #1, PFormat(MVal(ContabilTot), "############");                     '20,31 Valor total Coluna contabil
           Print #1, PFormat(MVal(BaseCalculoTot), "############");                  '32,43 Valor total Coluna Base de Calculo
           Print #1, PFormat(MVal(OutrasTot), "############");                       '44,55 Valor total Coluna outras
           Print #1, PFormat(MVal(STPet), "############");                           '56,67 Valor total Coluna ST Petroleo
           Print #1, PFormat(MVal(STTot), "############");                           '68,79 Valor total Coluna ST Outros produtos
           Print #1, Left(PFormat(MVal(0), "############") + Space(22), 22)          'Finalizando Linha
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
End Sub
Private Sub Tipo09()
    ContabilTot = 0
    BaseCalculoTot = 0
    OutrasTot = 0
    STPet = 0
    STTot = 0
        
    SQL = " SELECT UF " + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(ValorContabil), 2) AS Contabil" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(icmsst),2) AS ST" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivSaidaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN ('6107', '6108', '6258', '6307', '6357')" + Chr(13)
    SQL = SQL + " GROUP BY UF" + Chr(13)
    SQL = SQL + " ORDER BY UF" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not TblCons.EOF Then
        TblCons.MoveFirst
       While Not TblCons.EOF
            Print #1, "09";                                                           '1,2 Tipo do Registro
            Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
            Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
            Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
            Print #1, TblCons("UF");                                                  '18,19 Sigla da Unidade da Federação
            Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '20,31 Valor Contábil de entradas
            ContabilTot = ContabilTot + TblCons("Contabil") * 100
            Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '32,43 Valor Base de Cálculo de entradas
            BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
            Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '44,55 Valor outras de entradas
            OutrasTot = OutrasTot + TblCons("Outras") * 100
            Print #1, Space(12);                                                      '56,67 Valor ICMS cobrado por substituição tributária petróleo energia elétrica
            Print #1, Trim(PFormat(TblCons("ST") * 100, "############"));             '68,79 Valor ICMS cobrado por substituição tributária outros produtos de entradas
            STTot = STTot + TblCons("ST") * 100
            Print #1, Space(22)                                                       'Finalizando linha
            TblCons.MoveNext
       Wend
    End If
    '*********************************************** Linha Totalizadora *************************************************************
    If TblCons.EOF Then
           Print #1, "09";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "ZZ";                                                           '18,19 Informa linha total Sigla da Unidade da Federação
           Print #1, PFormat(MVal(ContabilTot), "############");                     '20,31 Valor total Coluna contabil
           Print #1, PFormat(MVal(BaseCalculoTot), "############");                  '32,43 Valor total Coluna Base de Calculo
           Print #1, PFormat(MVal(OutrasTot), "############");                       '44,55 Valor total Coluna outras
           Print #1, PFormat(MVal(STPet), "############");                           '56,67 Valor total Coluna ST Petroleo
           Print #1, PFormat(MVal(STTot), "############");                           '68,79 Valor total Coluna ST Outros produtos
           Print #1, Left(PFormat(MVal(0), "############") + Space(22), 22)          'Finalizando Linha
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
End Sub
Private Sub Tipo10()
    ContabilTot = 0
    BaseCalculoTot = 0
    IsentasTot = 0
    OutrasTot = 0
    Cfop01 = "('1101', '1102', '1111', '1113', '1116', '1117', '1118', '1120', '1121', '1122', '1124', '1125', '1126', '1401', '1403', '1501')"
    Cfop02 = "('1151', '1152', '1153', '1154', '1408', '1409')"
    Cfop03 = "('1201', '1202', '1203', '1204', '1205', '1206', '1207', '1208', '1209', '1410', '1411', '1503', '1504')"
    Cfop04 = "('1251', '1252', '1253', '1254', '1255', '1256', '1257')"
    Cfop05 = "('1301', '1302', '1303', '1304', '1305', '1306')"
    Cfop06 = "('1351', '1352', '1353', '1354', '1355', '1356')"
    Cfop07 = "('1406', '1551', '1552')"
    Cfop08 = "('1407', '1556', '1557')"
    Cfop09 = "('1414', '1415', '1451', '1452', '1553', '1554', '1555', '1901', '1902', '1903', '1904', '1905', '1906', '1907', '1908', '1909', "
    Cfop09 = Cfop09 + "'1910', '1911', '1912', '1913', '1914', '1915', '1916', '1917', '1918', '1919', '1920', '1921', '1922', '1923', '1924', "
    Cfop09 = Cfop09 + "'1925', '1926', '1949')"
    
        '****************************************************** DO ESTADO ******************************************************************
        '**************************************** ABAIXO CORRESPONDE AS ENTRADAS POR OPERAÇÃO **********************************************
        For A = 1 To 9
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           If A = 7 Then: SQL = SQL + Cfop07
           If A = 8 Then: SQL = SQL + Cfop08
           If A = 9 Then: SQL = SQL + Cfop09
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If TblCons("Contabil") <> "" Then
           Print #1, "10";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "E";                                                            '18,18 Status de entrada/saída
           Print #1, "0";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil de entradas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo de entradas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46,57 Valor Isentas ou não tributadas de entradas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras de entradas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '***************************************************************************************************************************
           Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
    Cfop01 = "('2101', '2102', '2111', '2113', '2116', '2117', '2118', '2120', '2121', '2122', '2124', '2125', '2126', '2401', '2403', '2501')"
    Cfop02 = "('2151', '2152', '2153', '2154', '2408', '2409')"
    Cfop03 = "('2201', '2202', '2203', '2204', '2205', '2206', '2207', '2208', '2209', '2410', '2411', '2503', '2504')"
    Cfop04 = "('2251', '2252', '2253', '2254', '2255', '2256', '2257')"
    Cfop05 = "('2301', '2302', '2303', '2304', '2305', '2306')"
    Cfop06 = "('2351', '2352', '2353', '2354', '2355', '2356')"
    Cfop07 = "('2406', '2551', '2552')"
    Cfop08 = "('2407', '2556', '2557')"
    Cfop09 = "('2414', '2415', '2553', '2554', '2555', '2901', '2902', '2903', '2904', '2905', '2906', '2907', '2908', '2909', "
    Cfop09 = Cfop09 + "'2910', '2911', '2912', '2913', '2914', '2915', '2916', '2917', '2918', '2919', '2920', '2921', '2922', "
    Cfop09 = Cfop09 + "'2923', '2924', '2925', '2949')"
        '****************************************************** FORA DO ESTADO *************************************************************
        '****************************************** ABAIXO CORRESPONDE AS ENTRADAS POR OPERAÇÃO ********************************************
        For A = 1 To 9
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           If A = 7 Then: SQL = SQL + Cfop07
           If A = 8 Then: SQL = SQL + Cfop08
           If A = 9 Then: SQL = SQL + Cfop09
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If TblCons("Contabil") <> "" Then
           Print #1, "10";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "E";                                                            '18,18 Status de entrada/saída
           Print #1, "1";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil de entradas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo de entradas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46,57 Valor Isentas ou não tributadas de entradas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras de entradas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '***************************************************************************************************************************
           Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
    Cfop01 = "('3101', '3102', '3126', '3127')"
    Cfop02 = "('3201', '3202', '3205', '3206', '3207', '3211', '3503')"
    Cfop03 = "('3251', '3301', '3351', '3352', '3353', '3354', '3355', '3356')"
    Cfop04 = "('3551')"
    Cfop05 = "('3556')"
    Cfop06 = "('3553', '3930', '3949')"
        '*********************************************************** EXTERIOR *************************************************************
        '******************************************** ABAIXO CORRESPONDE AS ENTRADAS POR OPERAÇÃO *****************************************
        For A = 1 To 6
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If TblCons("Contabil") <> "" Then
           Print #1, "10";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "E";                                                            '18,18 Status de entrada/saída
           Print #1, "2";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil de entradas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo de entradas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46,57 Valor Isentas ou não tributadas de entradas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras de entradas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '***************************************************************************************************************************
           Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
        '***************************************************** Linha Totalizadora ***************************************************
           Print #1, "10";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "E";                                                            '18,18 Status de entrada/saída
           Print #1, "9";                                                            '19,19 Valor Fixo
           Print #1, "99";                                                           '20,21 Valor Fixo
           Print #1, PFormat(MVal(ContabilTot), "############");                     '22,33 Valor Contábil Total
           Print #1, PFormat(MVal(BaseCalculoTot), "############");                  '34,45 Valor Total da Base de Cálculo
           Print #1, PFormat(MVal(IsentasTot), "############");                      '46,57 Valor Total Isentas
           Print #1, PFormat(MVal(OutrasTot), "############");                       '58,69 Valor Total de Outras
           Print #1, Space(32)                                                       'Finalizando linha
End Sub
Private Sub Tipo11()
    ContabilTot = 0
    BaseCalculoTot = 0
    IsentasTot = 0
    OutrasTot = 0
    Cfop01 = "('5101', '5102', '5103', '5104', '5105', '5106', '5109', '5110', '5111', '5112', '5113', '5114', '5115', "
    Cfop01 = Cfop01 + "'5116', '5117', '5118', '5119', '5120', '5122', '5123', '5124', '5125', '5401', '5402', '5403', "
    Cfop01 = Cfop01 + "'5405', '5501', '5502')"
    Cfop02 = "('5151', '5151', '5153', '5155', '5156', '5408', '5409')"
    Cfop03 = "('5201', '5202', '5205', '5206', '5207', '5208', '5209', '5210', '5410', '5411', '5503')"
    Cfop04 = "('5251', '5252', '5253', '5254', '5255', '5256', '5257', '5258')"
    Cfop05 = "('5301', '5302', '5303', '5304', '5305', '5306', '5307')"
    Cfop06 = "('5351', '5352', '5353', '5354', '5355', '5356','5357')"
    Cfop07 = "('5412', '5413', '5414', '5415', '5451', '5551', '5552', '5553', '5554', '5555', '5556', '5557', '5901', "
    Cfop07 = Cfop07 + "'5902', '5903', '5904', '5905', '5906', '5907', '5908', '5909', '5910', '5911', '5912', '5913', "
    Cfop07 = Cfop07 + "'5914', '5915', '5916', '5917', '5918', '5919', '5920', '5921', '5922', '5923', '5924', '5925', "
    Cfop07 = Cfop07 + "'5926', '5927', '5928', '5929', '5931', '5932', '5949')"
        '*************************************************************** DO ESTADO *************************************************************
        '************************************************* ABAIXO CORRESPONDE AS SAIDAS POR OPERAÇÃO *******************************************
        For A = 1 To 7
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livSaidaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           If A = 7 Then: SQL = SQL + Cfop07
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons("Contabil") <> "" Then
           Print #1, "11";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "S";                                                            '18,18 Status de entrada/saída
           Print #1, "0";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil das Saidas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo das Saidas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46,57 Valor Isentas ou não tributadas das Saidas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras das Saidas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '***************************************************************************************************************************
           Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
    Cfop01 = "('6101', '6102', '6103', '6104', '6105', '6106', '6107', '6108', '6109', '6110', '6111', '6112', '6113', '6114', '6115', "
    Cfop01 = Cfop01 + "'6116', '6117', '6118', '6119', '6120', '6122', '6123', '6124', '6125', '6401', '6402', '6403', '6404', '6501', '6502')"
    Cfop02 = "('6151', '6152', '6153', '6155', '6156', '6408', '6409')"
    Cfop03 = "('6201', '6202', '6205', '6206', '6207', '6208', '6209', '6210', '6410', '6411', '6503')"
    Cfop04 = "('6251', '6252', '6253', '6254', '6255', '6256', '6257', '6258')"
    Cfop05 = "('6301', '6302', '6303', '6304', '6305', '6306', '6307')"
    Cfop06 = "('6351', '6352', '6353', '6354', '6355', '6356', '6357')"
    Cfop07 = "('6412', '6413', '6414', '6415', '6551', '6552', '6553', '6554', '6555', '6556', '6557', '6901', '6902', '6903', '6904', "
    Cfop07 = Cfop07 + "'6905', '6906', '6907', '6908', '6909', '6910', '6911', '6912', '6913', '6914', '6915', '6916', '6917', '6918', "
    Cfop07 = Cfop07 + "'6919', '6920', '6921', '6922', '6923', '6924', '6925', '6929', '6931', '6932', '6949')"
        '************************************************************ FORA DO ESTADO *************************************************************
        '*********************************************** ABAIXO CORRESPONDE AS SAIDAS POR OPERAÇÃO ***********************************************
        For A = 1 To 7
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livSaidaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           If A = 7 Then: SQL = SQL + Cfop07
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons("Contabil") <> "" Then
           Print #1, "11";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "S";                                                            '18,18 Status de entrada/saída
           Print #1, "1";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil das Saidas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo das Saidas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46, 57 Valor Isentas ou não tributadas das Saidas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras das Saidas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '***************************************************************************************************************************
           Set TblCons = Nothing
        Next A
    Cfop01 = "('7101', '7102', '7105', '7106', '7127', '7501')"
    Cfop02 = "('7201', '7202', '7205', '7207', '7210', '7211')"
    Cfop03 = "('7251', '7301', '7358')"
    Cfop04 = "('7551', '7553', '7556', '7930', '7949')"
        '************************************************************* EXTERIOR ******************************************************************
        '*********************************************** ABAIXO CORRESPONDE AS SAIDAS POR OPERAÇÃO ***********************************************
        For A = 1 To 4
        '****************************************************************************************************************************
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livSaidaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           If A = 7 Then: SQL = SQL + Cfop07
           Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons("Contabil") <> "" Then
           Print #1, "11";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "S";                                                            '18,18 Status de entrada/saída
           Print #1, "2";                                                            '19,19 Informar: 0=Estado, 1=Outras Unidades da Federação, 2=Exterior
           Print #1, Trim(PFormat(A, "##"));                                         '20,21 Verificar tabela de Tipo de Detalhamento
           Print #1, Trim(PFormat(TblCons("Contabil") * 100, "############"));       '22,33 Valor Contábil das Saidas
           ContabilTot = ContabilTot + TblCons("Contabil") * 100
           Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));    '34,45 Valor Base de Cálculo das Saidas
           BaseCalculoTot = BaseCalculoTot + TblCons("BaseCalculo") * 100
           Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));        '46, 57 Valor Isentas ou não tributadas das Saidas
           IsentasTot = IsentasTot + TblCons("Isentas") * 100
           Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"));         '58,69 Valor outras das Saidas
           OutrasTot = OutrasTot + TblCons("Outras") * 100
           Print #1, Space(32)                                                       'Finalizando linha
        End If
        '****************************************************************************************************************************
            Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
        '***************************************************** Linha Totalizadora ***************************************************
           Print #1, "11";                                                           '1,2 Tipo do Registro
           Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
           Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
           Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
           Print #1, "S";                                                            '18,18 Status de entrada/saída
           Print #1, "9";                                                            '19,19 Valor Fixo
           Print #1, "99";                                                           '20,21 Valor Fixo
           Print #1, PFormat(MVal(ContabilTot), "############");                     '22,33 Valor Contábil Total
           Print #1, PFormat(MVal(BaseCalculoTot), "############");                  '34,45 Valor Total da Base de Cálculo
           Print #1, PFormat(MVal(IsentasTot), "############");                      '46,57 Valor Total Isentas
           Print #1, PFormat(MVal(OutrasTot), "############");                       '58,69 Valor Total de Outras
           Print #1, Space(32)                                                       'Finalizando linha
End Sub
Private Sub Tipo13()
    Imobilizado = 0
    MatUso = 0
    TransImo = 0
    TransMatUso = 0
    RetInd = 0
    OutEnt = 0
        '****************************************************************************************************************************
    Cfop01 = "('1406', '1551', '2406', '2551', '3551')"
    Cfop02 = "('1407', '1556', '2407', '2556', '3556')"
    Cfop03 = "('1552', '2552')"
    Cfop04 = "('1557', '2557')"
    Cfop05 = "('1414', '1415', '1901', '1902', '1903', '1904', '1915', '1916', '2414', '2415', '2901', '2902', '2903', "
    Cfop05 = Cfop05 + "'2904', '2915', '2916', '3949')"
    Cfop06 = "('1306', '1356','1553', '1414', '1415', '1451', '1452', '1553', '1554', '1555', '1600','1601','1602','1900' "
    Cfop06 = Cfop06 + ",'1901', '1902', '1903', '1904', '1905', '1906', '1907', '1908', '1909', '1910', '1911', '1912', '1913', '1914', "
    Cfop06 = Cfop06 + "'1915','1916', '1917', '1918', '1919', '1920', '1921', '1922', '1923', '1924', '1925', '1926', '2553', "
    Cfop06 = Cfop06 + "'2415','2553', '2554', '2555', '2600','2902','2903', '2905', '2906', '2907', '2908', '2909', '2910', '2911', '2912', '2913', '2914', "
    Cfop06 = Cfop06 + "'2915','2916','2917','2918','2919','2920','2921', '2922', '2923', '2924', '2925')"
        '************************************************************* ENTRADAS ******************************************************************
        '******************************************* ABAIXO CORRESPONDE TOTALIZADORES POR COLUNA *************************************************
        For A = 1 To 6
           SQL = " SELECT " + Chr(13)
           SQL = SQL + " TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
           SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
           SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma " + Chr(13)
           SQL = SQL + " WHERE CFOP IN "
           If A = 1 Then: SQL = SQL + Cfop01
           If A = 2 Then: SQL = SQL + Cfop02
           If A = 3 Then: SQL = SQL + Cfop03
           If A = 4 Then: SQL = SQL + Cfop04
           If A = 5 Then: SQL = SQL + Cfop05
           If A = 6 Then: SQL = SQL + Cfop06
           Set TblCons = AbreTabela.SqlSELECT(SQL)
           If A = 1 Then: Imobilizado = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           If A = 2 Then: MatUso = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           If A = 3 Then: TransImo = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           If A = 4 Then: TransMatUso = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           If A = 5 Then: RetInd = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           If A = 6 Then: OutEnt = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
           Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
        Print #1, "13";                                                           '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
        Print #1, "E";                                                            '18,18 Status de entrada/saída
        Print #1, PFormat(MVal(Imobilizado), "############");                     '18,30 Valor Compras para o Ativo Imobilizado
        Print #1, PFormat(MVal(MatUso), "############");                          '31,42 Valor Aquisição de Material para Uso
        Print #1, PFormat(MVal(TransImo), "############");                        '43,54 Valor Transferências para o Ativo Imobilizado
        Print #1, PFormat(MVal(TransMatUso), "############");                     '55,66 Valor Transferência de Material para uso ou consumo
        Print #1, PFormat(MVal(RetInd), "############");                          '67,78 Valor Entradas e Retorno e/ou saídas e remessas
        Print #1, PFormat(MVal(OutEnt), "############");                          '79,90 Valor Outras entradas
        Print #1, PFormat(MVal(Imobilizado + MatUso + TransImo + TransMatUso + RetInd + OutEnt), "############") '91,102 Valor Total das colunas anteriores
        '****************************************************************************************************************************
    Imobilizado = 0
    MatUso = 0
    TransImo = 0
    TransMatUso = 0
    RetInd = 0
    OutEnt = 0
        '****************************************************************************************************************************
    Cfop01 = "('5414', '5415', '5901', '5902', '5903', '5904', '5915', '5916', '6414', '6415', '6901', '6902', '6903', "
    Cfop01 = Cfop01 + "'6904', '6915', '6916', '7949')"
'    Cfop02 = "('5412', '5413', '5551', '5552', '5553', '5554', '5555', '5556', '5557', '5905', '5906', '5906', '5907', "
'    Cfop02 = Cfop02 + "'5908', '5909', '5910', '5911', '5912', '5913', '5914', '5915', '5916', '5917', '5918', '5919', "
'    Cfop02 = Cfop02 + "'5920', '5921', '5922', '5923', '5924', '5925', '5926', '5929', '5932', '5949', '6412', '6413', "
'    Cfop02 = Cfop02 + "'6551', '6552', '6553', '6554', '6555', '6556', '6557', '6905', '6906', '6907', '6908', '6909', "
'    Cfop02 = Cfop02 + "'6910', '6911', '6912', '6913', '6914', '6915', '6916', '6917', '6918', '6919', '6920', '6921', "
'    Cfop02 = Cfop02 + "'6922', '6923', '6924', '6925', '6929', '6932', '6949', '7551', '7553', '7556', '7930', '7949') "
    Cfop02 = "('5412', '5413', '5414', '5415', '5451', '5551', '5552', '5553', '5554', '5555', '5556', '5557', '5901', '5902', '5903', '5904', '5905', '5906', '5906', '5907', "
    Cfop02 = Cfop02 + "'5908', '5909', '5910', '5911', '5912', '5913', '5914', '5915', '5916', '5917', '5918', '5919', "
    Cfop02 = Cfop02 + "'5920', '5921', '5922', '5923', '5924', '5925', '5926', '5927', '5928', '5929', '5931', '5932', '5949') "
        '************************************************************* SAIDAS ********************************************************************
        '******************************************* ABAIXO CORRESPONDE TOTALIZADORES POR COLUNA *************************************************
        For A = 1 To 2
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "  TRUNC(Sum(ValorContabil), 2) As Contabil " + Chr(13)
            SQL = SQL + " ,TRUNC(SUM(BaseCalculoICMS), 2) AS BaseCalculo " + Chr(13)
            SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas " + Chr(13)
            SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras " + Chr(13)
            SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livSaidaDma " + Chr(13)
            SQL = SQL + " WHERE CFOP IN "
            If A = 1 Then: SQL = SQL + Cfop01
            If A = 2 Then: SQL = SQL + Cfop02
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If A = 1 Then: RetInd = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
            If A = 2 Then: OutEnt = (MVal(TblCons("BaseCalculo")) + MVal(TblCons("Isentas")) + MVal(TblCons("Outras"))) * 100
            Set TblCons = Nothing
        Next A
        '****************************************************************************************************************************
        Print #1, "13";                                                           '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                             '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                               '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9); '9,17 Número de inscrição estadual
        Print #1, "S";                                                            '18,18 Status de entrada/saída
        Print #1, PFormat(MVal(Imobilizado), "############");                     '18,30 Valor Compras para o Ativo Imobilizado
        Print #1, PFormat(MVal(MatUso), "############");                          '31,42 Valor Aquisição de Material para Uso
        Print #1, PFormat(MVal(TransImo), "############");                        '43,54 Valor Transferências para o Ativo Imobilizado
        Print #1, PFormat(MVal(TransMatUso), "############");                     '55,66 Valor Transferência de Material para uso ou consumo
        Print #1, PFormat(MVal(RetInd), "############");                          '67,78 Valor Entradas e Retorno e/ou saídas e remessas
        Print #1, PFormat(MVal(OutEnt), "############");                          '79,90 Valor Outras entradas
        Print #1, PFormat(MVal(RetInd + OutEnt), "############")                  '91,102 Valor Total das colunas anteriores
        '****************************************************************************************************************************
End Sub
Private Sub Tipo14()
               
        SQL = "SELECT " + Chr(13)
        SQL = SQL + "   ROUND(TotalDebito, 2) AS TotalDebito" + Chr(13)
        SQL = SQL + " , ROUND(DeducaoTot, 2) AS DeducaoTot" + Chr(13)
        SQL = SQL + " , ROUND(ImpostoRecolher, 2) AS ImpostoRecolher" + Chr(13)
        SQL = SQL + " , ROUND(OutrosDebitosTot, 2) AS OutrosDebitosTot" + Chr(13)
        SQL = SQL + " , ROUND(EstornoCreditosTot, 2) AS EstornoCreditosTot" + Chr(13)
        SQL = SQL + " , ROUND((TotalDebito+EstornoCreditosTot+OutrosDebitosTot), 2) - ROUND((TotalCredito+EstornoDebitosTot+OutrosCreditosTot+DeducaoTot),2) AS SaldoDevedor" + Chr(13)
        SQL = SQL + " , ROUND(SaldoCredor, 2) AS SaldoCredor" + Chr(13)
        SQL = SQL + " , ROUND(TotalCredito, 2) AS TotalCredito" + Chr(13)
        SQL = SQL + " , ROUND(OutrosCreditosTot, 2) AS OutrosCreditosTot" + Chr(13)
        SQL = SQL + " , ROUND(EstornoDebitosTot, 2) AS EstornoDebitosTot" + Chr(13)
        SQL = SQL + " FROM LivSaldoApu" + Chr(13)
        SQL = SQL + " WHERE Empresa IN (" + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + ")" + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not TblCons.EOF Then
                Print #1, "14";                                                               '1,2 Tipo do Registro
                Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
                Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
                Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
                Print #1, Trim(PFormat(TblCons("TotalDebito") * 100, "############"));        '18,29 Valor Débito do Imposto Saídas Tributadas
                Print #1, Trim(PFormat(TblCons("OutrosDebitosTot") * 100, "############"));   '30,41 Valor Débito do Imposto Outros Débitos
                Print #1, Trim(PFormat(TblCons("EstornoCreditosTot") * 100, "############")); '42,53 Valor Débito do Imposto Estorno de Crédito
                Print #1, Trim(PFormat(TblCons("TotalCredito") * 100, "############"));       '54,65 Valor Crédito do Imposto Entradas Tributadas
                Print #1, Trim(PFormat(TblCons("OutrosCreditosTot") * 100, "############"));  '66,77 Valor Crédito do Imposto Outros Créditos
                Print #1, Trim(PFormat(TblCons("EstornoDebitosTot") * 100, "############"));  '78,89 Valor Crédito do Imposto Estorno de Débito
                Print #1, PFormat((0), "############")                                        '90,101 Valor Crédito do Imposto Saldo Credor Período Anterior
        Else
            Msg = "Não foi encontrado Apuração de ICMS! Faça a Apuração e gere novamente. "
            MsgBox Msg, vbInformation, Atenção
            Verifica = 1
        End If
        '****************************************************************************************************************************
End Sub
Private Sub Tipo15()
        '****************************************************************************************************************************
        If Not TblCons.EOF Then
                Print #1, "15";                                                               '1,2 Tipo do Registro
                Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
                Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
                Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
                Print #1, Trim(PFormat(TblCons("DeducaoTot") * 100, "############"));         '18,29 Valor Conta Corrente deduções
                Print #1, Trim(PFormat(TblCons("ImpostoRecolher") * 100, "############"));    '30,41 Valor Conta Corrente Imposto a recolher
                Print #1, Trim(PFormat(TblCons("TotalDebito") * 100, "############"));        '42,53 Valor Total do Débito
                Print #1, Trim(PFormat(TblCons("TotalCredito") * 100, "############"));       '54,65 Valor Total de Crédito
                Print #1, Trim(PFormat(TblCons("SaldoDevedor") * 100, "############"));       '66,77 Valor do saldo devedor
                Print #1, Trim(PFormat(TblCons("SaldoCredor") * 100, "############"));        '78,89 Valor do saldo credor
                Print #1, PFormat((0), "############")                                        '90,101 Valor de Diferencial de Alíquota
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
End Sub
Private Sub Tipo16()
        STEnt = 0
        IcmsInd = 0
        IcmsImo = 0
        '****************************************************************************************************************************
        SQL = " SELECT TRUNC(SUM(IcmsSt),2) AS IcmSt FROM " + "T" + UsuarioCodigo + "_LivEntradaDma" + Chr(13)
        SQL = SQL + " WHERE Cfop < '5000'" + Chr(13)
        SQL = SQL + " AND IcmsSt > 0" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        STEnt = MVal(TblCons("IcmSt"))
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT TRUNC(SUM(ImpostoIcms),2) AS Imposto FROM " + "T" + UsuarioCodigo + "_LivEntradaDma" + Chr(13)
        SQL = SQL + "WHERE Cfop IN ('3101', '3102', '3126', '3127')" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        IcmsInd = MVal(TblCons("Imposto"))
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT TRUNC(SUM(ImpostoIcms),2) AS Imposto FROM " + "T" + UsuarioCodigo + "_LivEntradaDma" + Chr(13)
        SQL = SQL + "WHERE Cfop IN ('3551', '3556')"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        IcmsImo = MVal(TblCons("Imposto"))
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Print #1, "16";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, PFormat(MVal(STEnt) * 100, "############");                         '18,29 Valor ICMS Substituição Tributária por antecipação (Entradas)
        Print #1, PFormat(MVal(0), "############");                                   '30,41 Valor ICMS Substituição Tributária por retenção (saídas)
        Print #1, PFormat(MVal(IcmsInd), "############");                             '42,53 Valor ICMS Importação para Industrialização/ Comercialização
        Print #1, PFormat(MVal(IcmsImo), "############");                             '54,65 Valor ICMS Importação para Imobilizado/ uso ou Consumo
        Print #1, PFormat(MVal(0), "############");                                   '66,77 Valor diferimento
        Print #1, PFormat(MVal(IcmsImo + IcmsInd), "############")                    '78,89 Valor do Imposto Recolhido - Conta Corrente
        '****************************************************************************************************************************
End Sub
Private Sub Tipo17()
        '****************************************************************************************************************************
        Print #1, "17";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, PFormat(MVal(0), "############");                                   '18,23 Número de Empregados no último dia do mês
        Print #1, PFormat(MVal(0), "############");                                   '24,30 KWH Consumidos no Período
        Print #1, PFormat(MVal(0), "############");                                   '31,41 Valor Recolhido a COFINS
        Print #1, PFormat(MVal(0), "############");                                   '42,53 Valor ICMS creditado na compra sul/sudeste
        Print #1, PFormat(MVal(0), "############");                                   '54,65 Valor ICMS creditado na compra norte/ne/c. oeste
        Print #1, PFormat(MVal(0), "############");                                   '66,77 Valor ICMS creditado na compra do estado e exterior
        Print #1, PFormat(MVal(0), "############")                                    '78,89 Valor ICMS creditado na compra norte/ne/c. oeste
        'Print #1, PFormat(MVal(0), "############")                                    '90,101 Valor ICMS Valor ICMS creditado na compra
        '****************************************************************************************************************************
End Sub
Private Sub Tipo18()
        '****************************************************************************************************************************
        Print #1, "18";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, PFormat(MVal(0), "############");                                   '18,29 Valor ICMS creditado na compra
        Print #1, PFormat(MVal(0), "############");                                   '30,41 Valor do saldo anterior do crédito fiscal
        Print #1, PFormat(MVal(0), "############");                                   '42,53 Valor do crédito fiscal  na exportação
        Print #1, PFormat(MVal(0), "############");                                   '54,65 Valor do crédito fiscal na exportação
        Print #1, PFormat(MVal(0), "############");                                   '66,77 Valor para  pagamento do ICMS normal
        Print #1, PFormat(MVal(0), "############")                                    '78,89 Valor de transferencia para outros
        'Print #1, PFormat(MVal(0), "############")                                    '90,101 Valor transferido para terceiros
        '****************************************************************************************************************************
End Sub
Private Sub Tipo19()
        '****************************************************************************************************************************
        Print #1, "19";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, PFormat(MVal(0), "############");                                   '18,29 Valor do crédito fiscal acumulado na exportação
        Print #1, PFormat(MVal(0), "############");                                   '30,41 Valor do crédito fiscal acumulado na exportação
        Print #1, PFormat(MVal(0), "############");                                   '42,53 Valor do crédito fiscal  na exportação
        Print #1, PFormat(MVal(0), "############");                                   '54,65 Valor do saldo anterior do crédito fiscal acumulado
        Print #1, PFormat(MVal(0), "############");                                   '66,77 Valor do crédito gerado no mês decorrente do diferimento
        Print #1, PFormat(MVal(0), "############");                                   '78,89 Valor do crédito gerado no mês decorrente da isenção
        Print #1, PFormat(MVal(0), "############")                                    '90,101 Valor transferido para terceiros
        '****************************************************************************************************************************
End Sub
Private Sub Tipo20()
        '****************************************************************************************************************************
        Print #1, "20";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, PFormat(MVal(0), "############");                                   '18,29 Valor do crédito gerado no mês de outros motivos
        Print #1, PFormat(MVal(0), "############");                                   '30,41 Valor do crédito utilizado no mês para pagamento do ICMS normal
        Print #1, PFormat(MVal(0), "############");                                   '42,53 Valor do crédito utilizado no mês na importacao
        Print #1, PFormat(MVal(0), "############");                                   '54,65 Valor do crédito utilizado no mês decorrente de denúncia
        Print #1, PFormat(MVal(0), "############");                                   '66,77 Valor do crédito utilizado no mês decorrente de autuação fiscal
        Print #1, PFormat(MVal(0), "############")                                    '78,89 Valor do crédito utilizado no mês transferido
        '****************************************************************************************************************************
End Sub
Private Sub Tipo21()
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " REPLACE(REPLACE(REPLACE(C.CRC,'.',''),'/',''),'-','') AS CRC" + Chr(13)
        SQL = SQL + " , CE.Uf AS Uf" + Chr(13)
        SQL = SQL + " , C.Contabilista AS Responsavel" + Chr(13)
        SQL = SQL + " , C.Endereco" + Chr(13)
        SQL = SQL + " , C.Bairro" + Chr(13)
        SQL = SQL + " , C.Numero" + Chr(13)
        SQL = SQL + " , C.Fone" + Chr(13)
        SQL = SQL + " , C.Cep" + Chr(13)
        SQL = SQL + " , SUBSTR(CA.Codigo,4,5) AS CodMunicipio" + Chr(13)
        SQL = SQL + " , CA.Nome AS DescMuni" + Chr(13)
        SQL = SQL + " FROM ContContador C, Cep CE, Cadmunicipio CA" + Chr(13)
        SQL = SQL + " WHERE C.Cep = CE.Codigo" + Chr(13)
        SQL = SQL + " AND CE.Nome = CA.Nome" + Chr(13)
        SQL = SQL + " AND CE.UF = CA.UF" + Chr(13)
        SQL = SQL + " AND CE.Uf IS NOT NULL" + Chr(13)
        SQL = SQL + " AND C.Contabilista IS NOT NULL" + Chr(13)
        SQL = SQL + " AND C.Endereco IS NOT NULL" + Chr(13)
        SQL = SQL + " AND Empresa IN (" + MSqlStr(Left(ListaEmpresaSelecionado.List(0), 2)) + ")" + Chr(13)
        SQL = SQL + " GROUP BY C.CRC" + Chr(13)
        SQL = SQL + " , CE.Uf" + Chr(13)
        SQL = SQL + " , C.Contabilista" + Chr(13)
        SQL = SQL + " , C.Endereco" + Chr(13)
        SQL = SQL + " , C.Bairro" + Chr(13)
        SQL = SQL + " , C.Numero" + Chr(13)
        SQL = SQL + " , C.Fone" + Chr(13)
        SQL = SQL + " , C.Cep" + Chr(13)
        SQL = SQL + " , CA.Codigo" + Chr(13)
        SQL = SQL + " , CA.Nome" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not TblCons.EOF Then
                Print #1, "21";                                                               '1,2 Tipo do Registro
                Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
                Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
                Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
                If TblCons("CRC") <> "" Then
                    Print #1, Left(PFormat(TblCons("CRC"), "#######") + Space(7), 7);         '18,24 Número do CRC do contabilista responsável pela DMA
                    Print #1, TblCons("UF");                                                  '25,26 Unidade da Federação do CRC do Contabilista
                Else
                    Print #1, Space(7);                                                       '18,24 Número do CRC do contabilista responsável pela DMA
                    Print #1, Space(2);                                                       '25,26 Unidade da Federação do CRC do Contabilista
                End If
                Print #1, Left(TblCons("Responsavel") + Space(35), 35);                      '27,61 Nome do contabilista ou responsável pela DMA
                If Left(TblCons("Endereco"), 1) = "R" Or Left(TblCons("Endereco"), 1) = "A" Then
                    Print #1, Left(Left(TblCons("Endereco"), 1) + Space(3), 3);               '62,64 Tipo de logradouro do endereço do contabilista
                Else
                    Print #1, Left("R" + Space(3), 3);                                        '62,64 Tipo de logradouro do endereço do contabilista
                End If
                If Left(TblCons("Endereco"), 3) = "Rua" Or Left(TblCons("Endereco"), 3) = "RUA" Then
                    Print #1, Left(Trim(Mid(TblCons("Endereco"), 5)) + Space(30), 30);        '65,94 Descrição do logradouro
                Else
                    Print #1, Left(Trim(TblCons("Endereco")) + Space(30), 30);                '65,94 Descrição do logradouro
                End If
                Print #1, TblCons("UF");                                                      '95,96 Unidade da Federação do CRC do Contabilista
                Print #1, Space(5)                                                            'Finalizando linha
        Else
            Msg = "Inconsistencia no Cadastro do Contador verifique os campos: " & vbCr & "   -CRC, " & vbCr & "   -Nome do Contador, " & vbCr & "   -Endereço, " & vbCr & "   -CEP, " & vbCr & "   -UF. " & vbCr & "Gere novamente! " & vbCr & ""
            MsgBox Msg, vbInformation, Atenção
            Verifica = 1
        End If
End Sub
Private Sub Tipo22()
        '****************************************************************************************************************************
        If Not TblCons.EOF Then
                Print #1, "22";                                                               '1,2 Tipo do Registro
                Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
                Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
                Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
                Print #1, Left(TblCons("Bairro") + Space(16), 16);                            '18,33 Bairro do logradouro
                Print #1, Left(TblCons("Numero") + Space(9), 9);                              '34,42 Número do logradouro
                Print #1, Left(TblCons("Fone") + Space(16), 16);                              '43,58 Número de Telefone do Contabilista
                Print #1, TblCons("Cep");                                                     '59,66 Número de CEP do Contabilista
                If TblCons("Uf") = "BA" Then
                    Print #1, TblCons("CodMunicipio");                                        '67,71 Código do Município do Contabilista
                Else
                    Print #1, "00000";                                                        '67,71 Código do Município do Contabilista
                End If
                Print #1, Left(TblCons("DescMuni") + Space(31), 31)                           '72,101 Descrição  do Município do Contabilista
        End If
        '****************************************************************************************************************************
        Set TblCons = Nothing
End Sub
Private Sub Tipo40()
'    ESTAS INFOMAÇÕES SERÃO GERADAS NO TIPO 49 ICMS NÃO DEDUTIVEL
'    SQL = " SELECT " + Chr(13)
'    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
'    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
'    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
'    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma" + Chr(13)
'    SQL = SQL + " WHERE Cfop IN ('1949')" + Chr(13)
'    Set TblCons = AbreTabela.SqlSELECT(SQL)
'    '****************************************************************************************************************************
'    Print #1, "40";                                                               '1,2 Tipo do Registro
'    Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
'    Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
'    Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
'    Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
'    Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
'    Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
'    '****************************************************************************************************************************
'    Set TblCons = Nothing

End Sub
Private Sub Tipo48()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN " + "('1306','1356', '1414', '1415', '1451', '1452', '1553','1554','1555','1600','1601','1602','1900', '1901', '1902','1903', '1904', '1905','1906','1907','1908','1909',"
    SQL = SQL + "'1910', '1911', '1912','1913','1914','1915','1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "48";                                                               '1,2 Tipo do Registro
    Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
    Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
    Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
    Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
    Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
    Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
    '****************************************************************************************************************************
    Set TblCons = Nothing

End Sub
Private Sub Tipo49()
    
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN ('1949')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not IsNull(TblCons("BaseCalculo")) Then
        Print #1, "49";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
        Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
        Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    
End Sub
Private Sub Tipo58()
    
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN " + "('2415','2553','2554','2555','2600','2902','2903','2905','2906','2907','2908','2909','2910','2911'"
    SQL = SQL + ",'2912','2913','2914','2915','2916','2917','2918','2919','2920','2921','2922','2923','2924','2925')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "58";                                                               '1,2 Tipo do Registro
    Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
    Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
    Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
    Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
    Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
    Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
    '****************************************************************************************************************************
    Set TblCons = Nothing
    
End Sub
Private Sub Tipo59()

    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livEntradaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN ('2949')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not IsNull(TblCons("BaseCalculo")) Then
        Print #1, "59";                                                               '1,2 Tipo do Registro
        Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
        Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
        Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
        Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
        Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
        Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing

End Sub
Private Sub Tipo66()

    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  TRUNC(Sum(BaseCalculoICMS), 2) As BaseCalculo" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(IsentasICMS), 2) AS Isentas" + Chr(13)
    SQL = SQL + " ,TRUNC(SUM(OutrasICMS), 2) AS Outras" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_livSaidaDma" + Chr(13)
    SQL = SQL + " WHERE Cfop IN ('5412', '5413', '5414', '5415', '5451', '5551', '5552', '5553', '5554', '5555', '5556', '5557', '5901', " + Chr(13)
    SQL = SQL + " '5902', '5903', '5904', '5905', '5906', '5907', '5908', '5909', '5910', '5911', '5912', '5913', " + Chr(13)
    SQL = SQL + " '5914', '5915', '5916', '5917', '5918', '5919', '5920', '5921', '5922', '5923', '5924', '5925', " + Chr(13)
    SQL = SQL + " '5926', '5927', '5928', '5929', '5931', '5932', '5949')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "66";                                                               '1,2 Tipo do Registro
    Print #1, Format(TblWorkEmp("Data"), "YYYY");                                 '3,6 Ano de Referência da DMA
    Print #1, Format(TblWorkEmp("Data"), "MM");                                   '7,8 Mês de referência da DMA
    Print #1, Left(PFormat(TblConsCad("InscEst"), "########") + Space(9), 9);     '9,17 Número de inscrição estadual
    Print #1, Trim(PFormat(TblCons("BaseCalculo") * 100, "############"));        '18,29 Valor referente a Base de Cálculo
    Print #1, Trim(PFormat(TblCons("Isentas") * 100, "############"));            '30,41 Valor referente a Isentas
    Print #1, Trim(PFormat(TblCons("Outras") * 100, "############"))              '42,53 Valor referente a Outras
    '****************************************************************************************************************************
    Set TblCons = Nothing
    
End Sub
Private Sub Tipo99()

    Print #1, "99";                                                               '1,2 Tipo do Registro
    Print #1, PFormat("1", "#####")                                               '3,7 Quantidade de DMA existente no arquivo
    
End Sub
Private Sub CmdImpOk_Click()
    
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '************************************************************ GEMS **********************************************************
    GemsDma
    '*********************************************************** PEDIDOS ********************************************************
    PedidosDma
    '****************************************************************************************************************************
    Gerar
End Sub
Private Sub GemsDma()
     Dim TblConsEstgems As Recordset
     On Error Resume Next
     SQL = "DELETE LivEntradaTmp"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     On Error Resume Next
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaDma"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     On Error Resume Next
     SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaDMA  AS SELECT * FROM LivEntradaTmp"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     Me.Caption = Titulo + "   GEMS ..."
     '****************************************************************************************************************************
     SQL = " SELECT Est.Registro, " + Chr(13)
     SQL = SQL + " Est.Empresa, " + Chr(13)
     SQL = SQL + " Est.ValorContabil AS ValorContabilGems, " + Chr(13)
     SQL = SQL + " Est.BaseIcms, " + Chr(13)
     SQL = SQL + " Est.Icms, " + Chr(13)
     SQL = SQL + " Est.UsuarioCadastro, " + Chr(13)
     SQL = SQL + " Est.PautaFiscal," + Chr(13)
     SQL = SQL + " Est.RegFiscal, " + Chr(13)
     SQL = SQL + " Est.Data, " + Chr(13)
     SQL = SQL + " Est.DocumentoData, " + Chr(13)
     SQL = SQL + " Est.DocumentoEspecie, " + Chr(13)
     SQL = SQL + " Est.Documento, " + Chr(13)
     SQL = SQL + " Est.DocumentoSerie, " + Chr(13)
     SQL = SQL + " Est.DocumentoEmitente, " + Chr(13)
     SQL = SQL + " C.UF AS UF, " + Chr(13)
     SQL = SQL + " Fis.Aliquota ," + Chr(13)
     SQL = SQL + " Fis.IcmsBase + Fis.IcmsIsento + Fis.IcmsOutras + Fis.IcmsSt + Fis.IpiCredito AS Contabil, " + Chr(13)
     SQL = SQL + " Fis.IcmsBase, " + Chr(13)
     SQL = SQL + " Fis.IcmsSt, " + Chr(13)
     SQL = SQL + " Fis.IcmsIsento, " + Chr(13)
     SQL = SQL + " Fis.IcmsOutras + Fis.IpiCredito + Fis.IcmsSt AS IcmsOutras, " + Chr(13)
     SQL = SQL + " Fis.IpiBase," + Chr(13)
     SQL = SQL + " Fis.IpiIsento, " + Chr(13)
     SQL = SQL + " Fis.IpiOutras, " + Chr(13)
     SQL = SQL + " Fis.IpiCredito, " + Chr(13)
     SQL = SQL + " Fis.TipoMovimento, " + Chr(13)
     SQL = SQL + " Fis.Decreto, " + Chr(13)
     SQL = SQL + " Fis.Cfop, " + Chr(13)
     SQL = SQL + " Fis.IcmsImposto " + Chr(13)
     SQL = SQL + " FROM " + Chr(13)
     SQL = SQL + " EstGems Est, " + Chr(13)
     SQL = SQL + " EstGemsFiscais Fis, " + Chr(13)
     SQL = SQL + " CadFornecedor Forn, " + Chr(13)
     SQL = SQL + " Cep C, " + Chr(13)
     SQL = SQL + " CadTipoMovimento Tip " + Chr(13)
     SQL = SQL + " WHERE Forn.Codigo = Est.DocumentoEmitente " + Chr(13)
     SQL = SQL + " AND Forn.Cep = C.Codigo " + Chr(13)
     SQL = SQL + " AND Est.Empresa IN ("
     For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
     Next A
     SQL = SQL + " ) " + Chr(13)
     SQL = SQL + " AND Est.EmpresaEntrada IN ("
     For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
     Next A
     SQL = SQL + " ) " + Chr(13)
     SQL = SQL + " AND Est.Data BETWEEN " + DatMinSql
     SQL = SQL + " AND " + DatMaxSql
     SQL = SQL + " AND Est.Registro = Fis.Registro " + Chr(13)
     SQL = SQL + " AND Est.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal = 'X') " + Chr(13)
     SQL = SQL + " AND Est.Cfop <> " + MSqlStr("9999") + Chr(13)
     SQL = SQL + " AND Est.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms ='X') " + Chr(13)
     SQL = SQL + " AND Fis.TipoMovimento = Tip.Codigo " + Chr(13)
     SQL = SQL + " AND Fis.Cfop < " + MSqlStr("5000") + Chr(13)
     SQL = SQL + " AND Tip.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
     SQL = SQL + " ORDER BY Est.Data, Est.Registro " + Chr(13)
     Temp = PSqlCount(SQL)
     Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
     
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Value = 0
     Termometro.Max = Temp + 1
     
     If Not (TblConsEstgems.EOF) Then
        TblConsEstgems.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsEstgems.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = Titulo + " Analisando GEMS: " + TblConsEstgems("Registro") + " ..."
            '********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaDma (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Empresa, " + Chr(13)
            SQL = SQL + " Usuario, " + Chr(13)
            SQL = SQL + " RegFiscal, " + Chr(13)
            SQL = SQL + " DataEntrada, " + Chr(13)
            SQL = SQL + " DataEmissao, " + Chr(13)
            SQL = SQL + " Especie, " + Chr(13)
            SQL = SQL + " Numeracao, " + Chr(13)
            SQL = SQL + " Serie, " + Chr(13)
            SQL = SQL + " Fornecedor, " + Chr(13)
            SQL = SQL + " TipoMovimento, " + Chr(13)
            SQL = SQL + " Decreto, " + Chr(13)
            SQL = SQL + " NaturezaDip, " + Chr(13)
            SQL = SQL + " Cfop, " + Chr(13)
            SQL = SQL + " Ciopi, " + Chr(13)
            SQL = SQL + " Referencia, " + Chr(13)
            SQL = SQL + " UF, " + Chr(13)
            SQL = SQL + " ValorContabil, " + Chr(13)
            SQL = SQL + " ValorContabilNC, " + Chr(13)
            SQL = SQL + " PautaFiscal, " + Chr(13)
            SQL = SQL + " IcmsOperacao, " + Chr(13)
            SQL = SQL + " IcmsOperacao1, " + Chr(13)
            SQL = SQL + " IcmsOperacao2, " + Chr(13)
            SQL = SQL + " IcmsOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIcms, " + Chr(13)
            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
            SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
            SQL = SQL + " AliquotaIcms, " + Chr(13)
            SQL = SQL + " ImpostoIcms, " + Chr(13)
            SQL = SQL + " IsentasIcms, " + Chr(13)
            SQL = SQL + " OutrasIcms, " + Chr(13)
            SQL = SQL + " IcmsST, " + Chr(13)
            SQL = SQL + " Complemento, " + Chr(13)
            SQL = SQL + " IpiOperacao, " + Chr(13)
            SQL = SQL + " IpiOperacao1, " + Chr(13)
            SQL = SQL + " IpiOperacao2, " + Chr(13)
            SQL = SQL + " IpiOperacao3, " + Chr(13)
            SQL = SQL + " TipoTributacaoIpi, " + Chr(13)
            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
            SQL = SQL + " AliquotaIpi, " + Chr(13)
            SQL = SQL + " ImpostoIpi, " + Chr(13)
            SQL = SQL + " IsentasIpi, " + Chr(13)
            SQL = SQL + " OutrasIpi, " + Chr(13)
            SQL = SQL + " Observacao) " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + ", " + Chr(13)                      'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                           'Empresa
            SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + ", " + Chr(13)        'Usuario
            SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + ", " + Chr(13)                     'RegFiscal
            MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEntrada
            MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                               'DataEmissao
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + ", " + Chr(13)              'Especie
            SQL = SQL + MSqlStr(Right(Trim(TblConsEstgems("Documento")), 6)) + ", " + Chr(13)     'Numeracao
            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + ", " + Chr(13)            'Serie
            Else
                SQL = SQL + MSqlStr("") + ", " + Chr(13)                                          'Serie
            End If
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + ", " + Chr(13)             'Fornecedor
            SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + ", " + Chr(13)                 'TipoMovimento
            SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + ", " + Chr(13)                       'Decreto
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'NaturezaDip
            SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + ", " + Chr(13)                          'Cfop
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Ciopi
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                            'Referencia
            SQL = SQL + MSqlStr(TblConsEstgems("UF")) + ", " + Chr(13)                            'UF
            SQL = SQL + MSqlNum(TblConsEstgems("Contabil")) + ", " + Chr(13)                      'ValorContabil
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'ValorContabilNC
            SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + ", " + Chr(13)                   'PautaFiscal
            '********************************************************************************************************************
            TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IcmsOperacao
            If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
                Tip = "1"
            End If
            '********************************************************************************************************************
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase")) + ", " + Chr(13)                      'IcmsOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IcmsOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'IcmsOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase")) + ", " + Chr(13)                      'BaseCalculoIcms
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIcmsNC
            SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + ", " + Chr(13)                      'AliquotaIcms
            Imposto = TblConsEstgems("IcmsImposto")
            If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
            If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("Icms")
            SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                         'ImpostoIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                    'IsentasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                    'OutrasIcms
            SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + ", " + Chr(13)                        'IcmsST
            Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsEstgems("IcmsOutras"))
            SQL = SQL + MSqlNum(Complemento) + ", " + Chr(13)                                     'Complemento
            TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
            SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                     'IpiOperacao
            If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
                Tip = "2"
            End If
            If MVal(TblConsEstgems("IpiBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + ", " + Chr(13)                       'IpiOperacao1
            SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + ", " + Chr(13)                     'IpiOperacao2
            SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + ", " + Chr(13)                     'IpiOperacao3
            SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                             'TipoTributacaoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'AliquotaIpi
            SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + ", " + Chr(13)                    'ImpostoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'IsentasIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'OutrasIpi
            SQL = SQL + MSqlStr(" ") + ") "                                                       'Observacao
            AbreTabela.SqlSELECT (SQL)
            TblConsEstgems.MoveNext
        Wend
     End If
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub PedidosDma()
     Dim TblConsPedido As Recordset
     
     On Error Resume Next
     SQL = "DELETE LivsaidaTmp"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     On Error Resume Next
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaDma"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     On Error Resume Next
     SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaDma  AS SELECT * FROM LivsaidaTmp"
     AbreTabela.SqlSELECT (SQL)
     On Error GoTo 0
     '****************************************************************************************************************************
     Me.Caption = Titulo + "   PEDIDOS ..."
     '****************************************************************************************************************************
     SQL = " SELECT " + Chr(13)
     SQL = SQL + " Ped.Registro," + Chr(13)
     SQL = SQL + " Ped.UsuarioCadastro," + Chr(13)
     SQL = SQL + " Ped.RegFiscal," + Chr(13)
     SQL = SQL + " Ped.DataPedido," + Chr(13)
     SQL = SQL + " Ped.Nota," + Chr(13)
     SQL = SQL + " Ped.Serie," + Chr(13)
     SQL = SQL + " Ped.Destinatario," + Chr(13)
     SQL = SQL + " Ped.Icms AS IcmsBaseTotal," + Chr(13)
     SQL = SQL + " Ped.ValorContabil," + Chr(13)
     SQL = SQL + " PedF.Cfop," + Chr(13)
     SQL = SQL + " PedF.TipoMovimento," + Chr(13)
     SQL = SQL + " PedF.Decreto," + Chr(13)
     SQL = SQL + " PedF.IcmsBase + PedF.IcmsIsento + PedF.IcmsOutras + PedF.IpiCredito + PedF.IcmsSt AS Contabil," + Chr(13)
     SQL = SQL + " PedF.IcmsBase," + Chr(13)
     SQL = SQL + " PedF.Aliquota," + Chr(13)
     SQL = SQL + " PedF.IcmsIsento," + Chr(13)
     SQL = SQL + " PedF.IcmsOutras," + Chr(13)
     SQL = SQL + " NVL(PedF.IcmsSt,0) AS IcmsSt," + Chr(13)
     SQL = SQL + " PedF.IpiBase," + Chr(13)
     SQL = SQL + " PedF.IpiCredito," + Chr(13)
     SQL = SQL + " PedF.IpiIsento," + Chr(13)
     SQL = SQL + " PedF.IpiOutras," + Chr(13)
     SQL = SQL + " C.UF AS UF," + Chr(13)
     SQL = SQL + " Des.IeRg AS IeRg " + Chr(13)
     SQL = SQL + " FROM " + Chr(13)
     SQL = SQL + " VendaPedido Ped," + Chr(13)
     SQL = SQL + " VendaPedidoFiscais PedF," + Chr(13)
     SQL = SQL + " CadDestinatario Des," + Chr(13)
     SQL = SQL + " Cep C," + Chr(13)
     SQL = SQL + " CadTipoMovimento Tip" + Chr(13)
     SQL = SQL + " WHERE Ped.Registro = PedF.Registro " + Chr(13)
     SQL = SQL + " AND   Des.Cep = C.Codigo " + Chr(13)
     SQL = SQL + " AND   Des.Codigo = Ped.Destinatario" + Chr(13)
     SQL = SQL + " AND   PedF.TipoMovimento = Tip.Codigo" + Chr(13)
     SQL = SQL + " AND Ped.Empresa IN (" + Chr(13)
     For A = 0 To ListaEmpresaSelecionado.ListCount - 1
         If A <> 0 Then
         SQL = SQL + ", " + Chr(13)
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
     Next A
     SQL = SQL + " )" + Chr(13)
     SQL = SQL + " AND Ped.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
     SQL = SQL + " AND Ped.Nota IS NOT NULL " + Chr(13)
     SQL = SQL + " AND Ped.CanceladoOk IS NULL" + Chr(13)
     SQL = SQL + " AND (Ped.ValorContabil > 0  OR (Ped.ValorContabil = 0 OR Ped.Icms <> 0)) " + Chr(13)
     SQL = SQL + " AND PedF.Cfop > = " + MSqlStr("5000") + Chr(13)
     SQL = SQL + " AND Tip.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
     SQL = SQL + " AND Tip.LivrosIcms = " + MSqlStr("X") + Chr(13)
     'SQL = SQL + " AND VendaPedido.Registro = '01005973'                      ' DESMARQUE PARA TESTE"
     SQL = SQL + " ORDER BY Ped.DataPedido, Ped.Registro" + Chr(13)
     Temp = PSqlCount(SQL)
     Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
     
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Value = 0
     Termometro.Max = Temp + 1
     
     If Not (TblConsPedido.EOF) Then
        TblConsPedido.MoveFirst
        '************************************************************************************************************************
        While Not (TblConsPedido.EOF)
        '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Me.Caption = Titulo + " Analisando PEDIDOS: " + TblConsPedido("Registro") + " ..."
            '********************************************************************************************************************
            If Mid(TblConsPedido("Cfop"), 2, 3) <> "929" Then
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaDma (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNC, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNC, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                       'Empresa
                SQL = SQL + MSqlStr(TblConsPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                           'DataEmissao
                If TblConsPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                    'Especie
                Else
                    SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                    'Especie
                End If
                SQL = SQL + MSqlStr(TblConsPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsPedido("Serie"))) Then
                    If TblConsPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr(TblConsPedido("Serie")) + ", " + Chr(13)              'Serie
                    Else
                        SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                     'Serie
                End If
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                       'SubSerie
                SQL = SQL + MSqlStr(TblConsPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'NaturezaDip
                SQL = SQL + MSqlStr(TblConsPedido("Cfop")) + ", " + Chr(13)                       'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'Referencia
                SQL = SQL + MSqlStr(TblConsPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum(TblConsPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                SQL = SQL + MSqlNum(TblConsPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                If TblConsPedido("IeRg") = "ISENTO" Then
                    SQL = SQL + MSqlNum(TblConsPedido("Contabil")) + ", " + Chr(13)               'ValorContabilNC
                    SQL = SQL + MSqlNum(TblConsPedido("IcmsBase")) + ", " + Chr(13)               'BaseCalculoIcmsNC
                Else
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                     'ValorContabilNC
                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                     'BaseCalculoIcmsNC
                End If
                SQL = SQL + MSqlNum(TblConsPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                If TblConsPedido("IcmsBaseTotal") <> 0 And TblConsPedido("ValorContabil") = 0 Then
                    Imposto = MVal(TblConsPedido("IcmsBaseTotal"))
                Else
                    Imposto = MVal(TblConsPedido("IcmsBase")) * MVal(TblConsPedido("Aliquota")) / 100
                End If
                Imposto = Int(Imposto * 100 + 0.5) / 100
                SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                     'ImpostoIcms
                SQL = SQL + MSqlNum(TblConsPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                SQL = SQL + MSqlNum(TblConsPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                SQL = SQL + MSqlNum(TblConsPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                Complemento = 0: If TipoEmpresa = "C" Then Complemento = MVal(TblConsPedido("IpiCredito"))
                SQL = SQL + MSqlNum(Complemento) + ", " + Chr(13)                                 'Complemento
                SQL = SQL + MSqlNum(TblConsPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                If TblConsPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsPedido("IpiCredito") / TblConsPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                 'AliquotaIpi
                SQL = SQL + MSqlNum(TblConsPedido("IpiCredito")) + ", " + Chr(13)                 'ImpostoIpi
                SQL = SQL + MSqlNum(TblConsPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                SQL = SQL + MSqlNum(TblConsPedido("IpiOutras")) + ", " + Chr(13)                  'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                   'Observacao
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaDma (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " ValorContabilNc, " + Chr(13)
                SQL = SQL + " BaseCalculoIcmsNc, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                       'Empresa
                SQL = SQL + MSqlStr(TblConsPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                           'DataEmissao
                If TblConsPedido("Serie") <> "CT" Then
                    SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                    'Especie
                Else
                    SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                    'Especie
                End If
                SQL = SQL + MSqlStr(TblConsPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsPedido("Serie"))) Then
                    If TblConsPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr(TblConsPedido("Serie")) + ", " + Chr(13)              'Serie
                    Else
                        SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                     'Serie
                End If
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'SubSerie
                SQL = SQL + MSqlStr(TblConsPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'NaturezaDip
                SQL = SQL + MSqlStr(Left(TblConsPedido("Cfop"), 1) + "929") + ", " + Chr(13)      'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                        'Referencia
                SQL = SQL + MSqlStr(TblConsPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum(TblConsPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'BaseCalculoIcms
                SQL = SQL + MSqlNum(TblConsPedido("Contabil")) + ", " + Chr(13)                   'ValorContabilNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'BaseCalculoIcmsNC
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'AliquotaIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'ImpostoIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'IsentasIcms
                SQL = SQL + MSqlNum(TblConsPedido("Contabil")) + ", " + Chr(13)                   'OutrasIcms
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'IcmsST
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'Complemento
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'BaseCalculoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'AliquotaIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'ImpostoIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'IsentasIpi
                SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                         'OutrasIpi
                SQL = SQL + MSqlStr(" ") + ") "                                                   'Observacao
                AbreTabela.SqlSELECT (SQL)
            End If
            
            '********************************************************************************************************************
            TblConsPedido.MoveNext
        Wend
     End If
     Termometro.Value = Termometro.Max
     '****************************************************************************************************************************
     Me.Caption = Titulo
     '****************************************************************************************************************************
     Termometro.Visible = False
     Screen.MousePointer = 0
     '****************************************************************************************************************************
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtCaminho
    FrmCaminho.Show
End Sub

