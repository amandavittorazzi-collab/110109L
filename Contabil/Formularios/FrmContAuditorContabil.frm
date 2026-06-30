VERSION 5.00
Begin VB.Form FrmContAuditorContabil 
   Caption         =   "Verificar Problemas nas Movimentações - Contabilidade"
   ClientHeight    =   6375
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11280
   Icon            =   "FrmContAuditorContabil.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11280
   Begin VB.CommandButton CmdImpOK 
      Caption         =   "&Visualizar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   5600
      Picture         =   "FrmContAuditorContabil.frx":2CCA
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5040
      Width           =   2685
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   8280
      Picture         =   "FrmContAuditorContabil.frx":3594
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5040
      Width           =   2685
   End
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   11295
      Begin VB.Frame Frame2 
         Height          =   6015
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   11055
         Begin VB.CheckBox ChkTodas 
            Caption         =   "Executar Todas"
            Height          =   255
            Left            =   5520
            TabIndex        =   12
            Top             =   4500
            Value           =   1  'Checked
            Width           =   1695
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   8080
            MaxLength       =   10
            TabIndex        =   9
            ToolTipText     =   "Período Inicial"
            Top             =   4440
            Width           =   1150
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   9510
            MaxLength       =   10
            TabIndex        =   8
            ToolTipText     =   "Período Final"
            Top             =   4440
            Width           =   1150
         End
         Begin VB.Frame Frame3 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1515
            Left            =   120
            TabIndex        =   4
            Top             =   4320
            Width           =   5040
            Begin VB.ListBox ListaEmpresa 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1110
               Left            =   60
               TabIndex        =   5
               Top             =   180
               Width           =   4905
            End
         End
         Begin VB.Frame FraDisp 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4185
            Left            =   55
            TabIndex        =   2
            Top             =   130
            Width           =   10900
            Begin VB.ListBox ListaFiltro 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   3840
               Left            =   90
               Sorted          =   -1  'True
               TabIndex        =   3
               Top             =   210
               Width           =   10725
            End
         End
         Begin VB.Label Label2 
            Caption         =   "a"
            Height          =   255
            Left            =   9320
            TabIndex        =   11
            Top             =   4500
            Width           =   135
         End
         Begin VB.Label Label1 
            Caption         =   "Período:"
            Height          =   255
            Left            =   7380
            TabIndex        =   10
            Top             =   4500
            Width           =   615
         End
      End
   End
End
Attribute VB_Name = "FrmContAuditorContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim EmpresaAnalisada As String
Private Sub Form_Load()
    Dim Lst As Integer
    Dim List As Integer
    ServerOk = "OK"
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11393
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 930
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Cnpj <> '00.000.000/0051-50'" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    Lst = 0
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        If TblCons("Codigo") = TblWorkEmp("Empresa") Then List = Lst
        Lst = Lst + 1
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    ListaEmpresa.TopIndex = List
    ListaEmpresa.ListIndex = List
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    ListaFiltro.Clear
    ListaFiltro.AddItem (MLeftSt("01 Contabilização de ICMS das Notas de Entrada", 300) + "001")
    ListaFiltro.AddItem (MLeftSt("02 Contabilização de ICMS das Notas de Faturamento", 300) + "002")
    '****************************************************************************************************************************
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub TxtDataInicio_GotFocus()
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataInicio_LostFocus()
    If TxtDataInicio <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataInicio: Mascara: TxtDataInicio = MascRet
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataTermino_LostFocus()
    If TxtDataTermino <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataTermino: Mascara: TxtDataTermino = MascRet
        If Right(TxtDataInicio, 7) <> Right(TxtDataTermino, 7) Then
           TxtDataInicio.SetFocus
        End If
    End If
End Sub
Private Sub CmdImpOK_Click()
    If ListaFiltro.ListIndex < 0 And ChkTodas = 0 Then
       MsgBox "Selecione uma opção de Análise", vbExclamation, "Atenção !!!"
       Exit Sub
    End If
    '*********************************************************************************************
    Call VerificaInconsistencia(Right(ListaFiltro.List(ListaFiltro.ListIndex), 3), ChkTodas.Value)
End Sub
Private Sub ListaEmpresa_Click()
    EmpresaAnalisada = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
End Sub

Private Sub VerificaInconsistencia(OpcaoVerificacao As String, Todos As Integer)
    Dim Empresa As String
    Titulo = Me.Caption
    Me.Caption = "AGUARDE ANALISANDO... "
    Screen.MousePointer = vbHourglass
    Arq = PastaLinner + "PIS_COFINS_INCONSISTENCIA.TXT"
    Open Arq For Output As #1
    Print #1,
    If (OpcaoVerificacao = "001" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        Empresa = PLstSel("A", ListaEmpresa, 2, "L", True, "Eg.Empresa")
        '----------------------------------------------------------------------------
        SQL = " SELECT DISTINCT" + Chr(13)
        SQL = SQL + "        Eg.Empresa     Empresa" + Chr(13)
        SQL = SQL + "      , Eg.Data Data" + Chr(13)
        SQL = SQL + "      , Cf.Codigo      Cod_Forn" + Chr(13)
        SQL = SQL + "      , Cf.Razao       Nome_Forn" + Chr(13)
        SQL = SQL + "      , Eg.TipoMovimento" + Chr(13)
        SQL = SQL + "      , Eg.Registro" + Chr(13)
        SQL = SQL + "      , Eg.Documento   Nro_Nota" + Chr(13)
        SQL = SQL + "      , Eg.ValorTotal  Valor_Nota" + Chr(13)
        SQL = SQL + "      , ROUND(Ef.Valor_Icms,2)  Valor_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Cl.Valor,0) Valor_Icms_Cont" + Chr(13)
        SQL = SQL + "      , (ROUND(NVL(Ef.Valor_Icms,0),2) - NVL(Cl.Valor,0)) Dif_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Ca.Contabilidade,' ') Contabil" + Chr(13)
        SQL = SQL + "      , NVL(Ca.LivrosIcms,' ') Icms" + Chr(13)
        SQL = SQL + "      , TO_NUMBER(SUBSTR(Eg.RegFiscal,3,8)) Chave" + Chr(13)
        SQL = SQL + "   FROM EstGems             Eg" + Chr(13)
        SQL = SQL + "      , CadFornecedor       Cf" + Chr(13)
        SQL = SQL + "      , (SELECT Registro" + Chr(13)
        SQL = SQL + "             , SUM(NVL(IcmsImposto,0)) Valor_Icms" + Chr(13)
        SQL = SQL + "           FROM EstGemsFiscais" + Chr(13)
        SQL = SQL + "         GROUP BY Registro) Ef" + Chr(13)
        SQL = SQL + "      , (SELECT Debite" + Chr(13)
        SQL = SQL + "              , Credite" + Chr(13)
        SQL = SQL + "              , Valor" + Chr(13)
        SQL = SQL + "              , RegistroRateio" + Chr(13)
        SQL = SQL + "              , TipoMovimento" + Chr(13)
        SQL = SQL + "              , Data" + Chr(13)
        SQL = SQL + "          FROM  ContLancamento" + Chr(13)
        SQL = SQL + "         WHERE Vinculado = '1'" + Chr(13)
        SQL = SQL + "           AND TipoMovimento IN (SELECT Icms FROM CadTipoMovimento WHERE Icms <> '000')) Cl" + Chr(13)
        SQL = SQL + "      , CadTipoMovimento Ca" + Chr(13)
        SQL = SQL + "  WHERE Eg.Registro          = Ef.Registro" + Chr(13)
        SQL = SQL + "    AND TO_CHAR(TO_NUMBER(SUBSTR(Eg.RegFiscal,3,8))) = Cl.RegistroRateio  (+)" + Chr(13)
        SQL = SQL + "    AND Eg.Data = Cl.Data  (+)" + Chr(13)
        SQL = SQL + "    AND Eg.TipoMovimento     = Ca.Codigo" + Chr(13)
        SQL = SQL + "    AND Eg.DocumentoEmitente = Cf.Codigo" + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "    AND Eg.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   ORDER BY Eg.Empresa" + Chr(13)
        SQL = SQL + "         , Cf.Razao" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Empresa Data       Cod_Forn    Nome_Forn                                          TipoMovimento   Registro   Nro_Nota     Valor_Nota    Valor_Icms   Valor_Icms_Cont      Dif_Icms   Contabil  Icms   Chave    "
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(8), 8);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(11), 11);
                Print #1, Left(TblCons("Cod_Forn") + Space(12), 12);
                Print #1, Left(TblCons("Nome_Forn") + Space(51), 51);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("Registro") + Space(11), 11);
                Print #1, Left(TblCons("Nro_Nota") + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Nota"), "99999999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Icms"), "99999999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Icms_Cont"), "99999999#,##")) + Space(21), 21);
                Print #1, Left(Trim(PFormat(TblCons("Dif_Icms"), "99999999#,##")) + Space(11), 11);
                Print #1, Left(TblCons("Contabil") + Space(10), 10);
                Print #1, Left(TblCons("Icms") + Space(7), 7);
                Print #1, Left(CStr(TblCons("Chave")) + Space(11), 11)
                TblCons.MoveNext
            Wend
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "002" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        Empresa = PLstSel("A", ListaEmpresa, 2, "L", True, "Vp.Empresa")
        '----------------------------------------------------------------------------
        SQL = " SELECT DISTINCT" + Chr(13)
        SQL = SQL + "        'Pedido'       Tipo" + Chr(13)
        SQL = SQL + "      , Vp.DataPedido Data" + Chr(13)
        SQL = SQL + "      , Vp.Empresa     Empresa" + Chr(13)
        SQL = SQL + "      , Cd.Codigo      Cod_DEst_Ecf" + Chr(13)
        SQL = SQL + "      , Cd.Nome        Nome_DEst_Ecf" + Chr(13)
        SQL = SQL + "      , Vp.TipoMovimento" + Chr(13)
        SQL = SQL + "      , Vp.Registro" + Chr(13)
        SQL = SQL + "      , Vp.Nota        Nro_Documento" + Chr(13)
        SQL = SQL + "      , Vp.ValorTotal  Valor_Documento" + Chr(13)
        SQL = SQL + "      , ROUND(Vf.Valor_Icms,2)  Valor_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Cl.Valor,0) Valor_Icms_Cont" + Chr(13)
        SQL = SQL + "      , (ROUND(NVL(Vf.Valor_Icms,0),2) - NVL(Cl.Valor,0)) Dif_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Ca.Contabilidade,' ') Contabil" + Chr(13)
        SQL = SQL + "      , NVL(Ca.LivrosIcms,' ') Icms" + Chr(13)
        SQL = SQL + "      , TO_NUMBER(Vp.RegFiscal) Chave" + Chr(13)
        SQL = SQL + "   FROM VendaPedido         Vp" + Chr(13)
        SQL = SQL + "      , CadDestinatario     Cd" + Chr(13)
        SQL = SQL + "      , (SELECT Registro" + Chr(13)
        SQL = SQL + "             , SUM(NVL(IcmsImposto,0)) Valor_Icms" + Chr(13)
        SQL = SQL + "           FROM VendaPedidoFiscais" + Chr(13)
        SQL = SQL + "         GROUP BY Registro) Vf" + Chr(13)
        SQL = SQL + "      , (SELECT Debite" + Chr(13)
        SQL = SQL + "              , Credite" + Chr(13)
        SQL = SQL + "              , Valor" + Chr(13)
        SQL = SQL + "              , RegistroRateio" + Chr(13)
        SQL = SQL + "              , TipoMovimento" + Chr(13)
        SQL = SQL + "              , Data" + Chr(13)
        SQL = SQL + "          FROM  ContLancamento" + Chr(13)
        SQL = SQL + "         WHERE Vinculado = '6'" + Chr(13)
        SQL = SQL + "           AND TipoMovimento IN (SELECT Icms FROM CadTipoMovimento WHERE Icms <> '000')) Cl" + Chr(13)
        SQL = SQL + "      , CadTipoMovimento Ca" + Chr(13)
        SQL = SQL + "  WHERE Vp.Registro                      = Vf.Registro" + Chr(13)
        SQL = SQL + "    AND TO_CHAR(TO_NUMBER(Vp.RegFiscal)) = Cl.RegistroRateio  (+)" + Chr(13)
        SQL = SQL + "    AND Vp.DataPedido                    = Cl.Data            (+)" + Chr(13)
        SQL = SQL + "    AND Vp.TipoMovimento                 = Ca.Codigo" + Chr(13)
        SQL = SQL + "    AND Vp.Destinatario                  = Cd.Codigo" + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "    AND Vp.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND SUBSTR(Vp.Cfop,2,3) <> '929'" + Chr(13)
        SQL = SQL + " UNION ALL" + Chr(13)
        SQL = SQL + " SELECT DISTINCT" + Chr(13)
        SQL = SQL + "        'Ecf'          Tipo" + Chr(13)
        SQL = SQL + "      , Vp.Data Data" + Chr(13)
        SQL = SQL + "      ,  Vp.Empresa     Empresa" + Chr(13)
        SQL = SQL + "      , Vp.Ecf         Cod_Ecf" + Chr(13)
        SQL = SQL + "      , Cd.Modelo      Nome_Ecf" + Chr(13)
        SQL = SQL + "      , Vp.TipoMovimento" + Chr(13)
        SQL = SQL + "      , Vp.Registro" + Chr(13)
        SQL = SQL + "      , Vp.Ecf         Nro_Nota" + Chr(13)
        SQL = SQL + "      , Vp.ValorContabil  Valor_Ecf" + Chr(13)
        SQL = SQL + "      , ROUND(Vf.Valor_Icms,2)  Valor_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Cl.Valor,0) Valor_Icms_Cont" + Chr(13)
        SQL = SQL + "      , (ROUND(NVL(Vf.Valor_Icms,0),2) - NVL(Cl.Valor,0)) Dif_Icms" + Chr(13)
        SQL = SQL + "      , NVL(Ca.Contabilidade,' ') Contabil" + Chr(13)
        SQL = SQL + "      , NVL(Ca.LivrosIcms,' ') Icms" + Chr(13)
        SQL = SQL + "      , TO_NUMBER(Vp.RegFiscal) Chave" + Chr(13)
        SQL = SQL + "   FROM VendaEcf            Vp" + Chr(13)
        SQL = SQL + "      , LivEcf              Cd" + Chr(13)
        SQL = SQL + "      , (SELECT Registro" + Chr(13)
        SQL = SQL + "             , SUM(NVL(IcmsImposto,0)) Valor_Icms" + Chr(13)
        SQL = SQL + "           FROM VendaEcfFiscais" + Chr(13)
        SQL = SQL + "         GROUP BY Registro) Vf" + Chr(13)
        SQL = SQL + "      , (SELECT Debite" + Chr(13)
        SQL = SQL + "              , Credite" + Chr(13)
        SQL = SQL + "              , Valor" + Chr(13)
        SQL = SQL + "              , TO_NUMBER(RegistroRateio) RegistroRateio" + Chr(13)
        SQL = SQL + "              , TipoMovimento" + Chr(13)
        SQL = SQL + "              , Data" + Chr(13)
        SQL = SQL + "              , Origem" + Chr(13)
        SQL = SQL + "              , SUBSTR(RegistroRateio,2,2) Ecf" + Chr(13)
        SQL = SQL + "          FROM  ContLancamento" + Chr(13)
        SQL = SQL + "         WHERE Vinculado = '7'" + Chr(13)
        SQL = SQL + "           AND TipoMovimento IN (SELECT Icms FROM CadTipoMovimento WHERE Icms <> '000')) Cl" + Chr(13)
        SQL = SQL + "      , CadTipoMovimento Ca" + Chr(13)
        SQL = SQL + "  WHERE Vp.Registro                      = Vf.Registro" + Chr(13)
        SQL = SQL + "    AND TO_NUMBER(Vp.RegFiscal)          = Cl.RegistroRateio  (+)" + Chr(13)
        SQL = SQL + "    AND Vp.TipoMovimento                 = Ca.Codigo" + Chr(13)
        SQL = SQL + "    AND Vp.Ecf                           = Cd.Ecf" + Chr(13)
        SQL = SQL + "    AND Vp.Empresa                       = Cd.Empresa" + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "    AND Vp.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " ORDER BY Tipo" + Chr(13)
        SQL = SQL + "        , Empresa" + Chr(13)
        SQL = SQL + "        , Nro_Documento" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO..."
            Print #1,
            Print #1, "Tipo       Data       Empresa Cod_Dest    Nome_Dest                                          TipoMovimento   Registro    Nro_Doc   Valor_Documento    Valor_Icms   Valor_Icms_Cont    Dif_Icms    Contabil   Icms   Chave      "
            Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Tipo") + Space(11), 11);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(8), 8);
                Print #1, Left(TblCons("Cod_DEst_Ecf") + Space(12), 12);
                Print #1, Left(TblCons("Nome_DEst_Ecf") + Space(51), 51);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("Registro") + Space(12), 12);
                Print #1, Left(TblCons("Nro_Documento") + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Documento"), "99999999#,##")) + Space(19), 19);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Icms"), "99999999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("Valor_Icms_Cont"), "99999999#,##")) + Space(19), 19);
                Print #1, Left(Trim(PFormat(TblCons("Dif_Icms"), "99999999#,##")) + Space(12), 12);
                Print #1, Left(TblCons("Contabil") + Space(11), 11);
                Print #1, Left(TblCons("Icms") + Space(7), 7);
                Print #1, Left(CStr(TblCons("Chave")) + Space(11), 11)
                TblCons.MoveNext
            Wend
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
        End If
        Set TblCons = Nothing
    End If
    Close
    Me.Caption = Titulo
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
