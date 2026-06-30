VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmEstGemsRxInvetCol 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Efetivação dos Movimentos de Saídas - Gerador de GEMS"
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
   Icon            =   "FrmEstGemsRxInvetCol.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   60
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
      Begin VB.Frame Frame1 
         Height          =   5900
         Left            =   100
         TabIndex        =   1
         Top             =   240
         Width           =   11100
         Begin VB.CommandButton CmdOK 
            Caption         =   "&OK"
            Height          =   800
            Left            =   570
            Picture         =   "FrmEstGemsRxInvetCol.frx":2CCA
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   5000
            Width           =   5000
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   5820
            Picture         =   "FrmEstGemsRxInvetCol.frx":3594
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   5000
            Width           =   5000
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   5490
            Top             =   5220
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
         Begin Threed.SSFrame SSFrame2 
            Height          =   4710
            Left            =   540
            TabIndex        =   4
            Top             =   210
            Width           =   10290
            _Version        =   65536
            _ExtentX        =   18150
            _ExtentY        =   8308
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
            Begin VB.Frame Frame3 
               Height          =   555
               Left            =   5190
               TabIndex        =   18
               Top             =   3550
               Width           =   4515
               Begin VB.OptionButton OptCusto 
                  Caption         =   "Médio de Estoque"
                  Height          =   285
                  Index           =   1
                  Left            =   2520
                  TabIndex        =   20
                  Top             =   180
                  Width           =   1575
               End
               Begin VB.OptionButton OptCusto 
                  Caption         =   "Transferência"
                  Height          =   285
                  Index           =   0
                  Left            =   240
                  TabIndex        =   19
                  Top             =   180
                  Width           =   1575
               End
            End
            Begin VB.Frame FraContagem 
               Height          =   555
               Left            =   540
               TabIndex        =   15
               Top             =   3550
               Width           =   3345
               Begin VB.OptionButton OptContagem 
                  Caption         =   "2 e 3 p/Certificação"
                  Height          =   225
                  Index           =   1
                  Left            =   1320
                  TabIndex        =   17
                  Top             =   180
                  Value           =   -1  'True
                  Width           =   1845
               End
               Begin VB.OptionButton OptContagem 
                  Caption         =   "Apenas 1"
                  Height          =   225
                  Index           =   0
                  Left            =   150
                  TabIndex        =   16
                  Top             =   180
                  Width           =   1095
               End
            End
            Begin VB.Frame Frame2 
               Caption         =   "Frame2"
               Height          =   30
               Left            =   1200
               TabIndex        =   14
               Top             =   3420
               Width           =   30
            End
            Begin VB.CheckBox ChkContagem 
               Caption         =   "Buscar Quantidade Diretamente da Contagem"
               Height          =   225
               Left            =   270
               TabIndex        =   13
               Top             =   3300
               Width           =   3765
            End
            Begin VB.OptionButton OptTipo 
               Caption         =   "ENTRADAS/SAÍDAS DIVERSAS"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Index           =   1
               Left            =   5160
               TabIndex        =   12
               Top             =   3000
               Width           =   3885
            End
            Begin VB.OptionButton OptTipo 
               Caption         =   "INVENTÁRIO"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Index           =   0
               Left            =   5160
               TabIndex        =   11
               Top             =   2700
               Value           =   -1  'True
               Width           =   1905
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   345
               Left            =   8010
               MaxLength       =   2
               TabIndex        =   10
               Top             =   1950
               Width           =   405
            End
            Begin VB.ListBox Lista 
               BackColor       =   &H00E3FDFB&
               Height          =   1500
               Left            =   660
               Sorted          =   -1  'True
               Style           =   1  'Checkbox
               TabIndex        =   8
               Top             =   1620
               Width           =   3000
            End
            Begin VBUProgressBarControl.VBUProgress Termometro 
               Height          =   255
               Left            =   90
               Top             =   4260
               Visible         =   0   'False
               Width           =   10005
               _ExtentX        =   17648
               _ExtentY        =   450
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
               Picture         =   "FrmEstGemsRxInvetCol.frx":3E5E
               FillStyle       =   1
               Value           =   50
               CaptionStyle    =   1
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Empresa a Gerar  a Gems :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   5160
               TabIndex        =   9
               Top             =   1980
               Width           =   2565
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "REGISTROS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   660
               TabIndex        =   7
               Top             =   1410
               Width           =   3000
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               Caption         =   "Verifique se a geração esta correta com valores a serem Gerados"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   585
               Left            =   570
               TabIndex        =   6
               Top             =   840
               Width           =   9135
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   "Esta rotina gera  GEMS de acordo com o Arquivo Inventário do Coletor de Dados"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   795
               Left            =   540
               TabIndex        =   5
               Top             =   120
               Width           =   9465
            End
         End
      End
   End
End
Attribute VB_Name = "FrmEstGemsRxInvetCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Usuario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM EstContagem WHERE LiberadoOk IS NOT NULL AND EfetivadoOk IS NULL AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Lista.AddItem (TblCons("Registro") + "  " + Format(TblCons("Data"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
        Lista.ListIndex = 0
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtEmpresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    FraContagem.Visible = False
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
       OptCusto(0).Value = True
    Else
       OptCusto(1).Value = True
    End If
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
       MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção  ! ! !"
       TxtEmpresa.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub ChkContagem_Click()
    If ChkContagem.Value = 1 Then
       FraContagem.Visible = True
    Else
       FraContagem.Visible = False
    End If
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    If PLstCount(Lista) = 0 Then Exit Sub
    Me.Hide
    If OptTipo(0).Value = True Then
        Msg = MsgBox("Deseja Realmente Gerar a Gems de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    Else
        Msg = MsgBox("Deseja Realmente Gerar a Gems de Diferença de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    End If
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    If OptTipo(0).Value = True Then
        Inventario
    Else
        DifInventario
    End If
End Sub
Private Sub Inventario()
    Dim Produto As String
    Dim Empresa As String
    Dim DataCol As String
    '****************************************************************************************************************************
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    For A = 0 To Lista.ListCount - 1
        If Lista.Selected(A) = True Then
           DataCol = Right(Lista.List(A), 10)
           Exit For
        End If
    Next A
    '****************************************************************************************************************************
    SQL = "SELECT Registro  FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
    SQL = SQL + " AND   TipoMovimento = " + AspTip + "777" + AspTip
    SQL = SQL + " AND   TipoGems = " + MSqlStr("5")
    SQL = SQL + " AND   Data = " + MSqlDat(DataCol)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Me.Hide
        MsgBox "Já existe a Gems de Inventário : " + TblCons("Registro") + Chr(13) + Chr(13) + "   Para a empresa : " + Empresa + " na data " + DataCol, vbExclamation, "Atenção ! ! !"
        Me.Show: DoEvents
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstContagemItem " + PLstSel("W", Lista, 10, "L", True, "Registro")
    Set TblConsCol = AbreTabela.SqlSELECT(SQL)
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblConsCol(0)
    Set TblConsCol = Nothing
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    If ChkContagem.Value = 0 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " I.Produto AS Produto,SUM(I.Quantidade) AS Quantidade" + Chr(13)
        SQL = SQL + " FROM EstContagem E,EstContagemItem I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE  E.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND    I.Produto = P.Codigo   " + Chr(13)
        SQL = SQL + PLstSel("A", Lista, 10, "L", True, "E.Registro") + Chr(13)
        SQL = SQL + " AND    DECODE(E.Setor,'00',P.Setor,E.Setor) = P.Setor" + Chr(13)
        SQL = SQL + " GROUP BY I.Produto"
        Set TblConsCol = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCol.EOF) Then
                Quantidade = 0
                Custo = 0: CustoTotal = 0
                AplicacaoTT = 0: AcTipo = ""
                For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
                '********************************************************************************************************************
                GoSub GeraHead
                '********************************************************************************************************************
                TblConsCol.MoveFirst
                While Not (TblConsCol.EOF)
                        Termometro.Value = Termometro.Value + 1
                        DoEvents
                        Produto = TblConsCol("Produto")
                        Quantidade = MVal(TblConsCol("Quantidade"))
                        If Quantidade <> 0 Then
                           If OptCusto(0).Value = True Then
                              CustoFinal = VerificarCusto("CustoTransferencia", Produto, Empresa, DataCol)
                           Else
                                '****************************************************************************************************************************
                                Call VerEstoque("EstMovimento", Empresa, Produto, Format(DataCol, "DD/MM/YYYY"), "Final")
                                '****************************************************************************************************************************
                                CustoFinal = EstoqueFimUni
                           End If
                        Else
                           CustoFinal = 0
                        End If
                        '****************************************************************************************************************************
                        CustoTotal = Quantidade * CustoFinal
                        If Quantidade > 0 Then
                            Custo = CustoTotal / Quantidade
                        Else
                            Custo = 0
                        End If
                        GoSub GeraProduto
                        Me.Caption = "Gems : " + Registro + "     Produto : " + Produto
                        TblConsCol.MoveNext
                Wend
                '****************************************************************************************************************************
                GoSub GeraAplicacao
                '****************************************************************************************************************************
                Termometro.Value = Termometro.Max
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
    Else
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " SUM(Qtd01) AS Qtd01," + Chr(13)
        SQL = SQL + " SUM(Qtd02) AS Qtd02," + Chr(13)
        SQL = SQL + " SUM(Qtd03) AS Qtd03" + Chr(13)
        SQL = SQL + " FROM EstContagemDvs" + Chr(13)
        SQL = SQL + " " + PLstSel("W", Lista, 10, "L", True, "Registro")
        SQL = SQL + " GROUP BY Produto"
        Set TblConsCol = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCol.EOF) Then
                Quantidade = 0
                Custo = 0: CustoTotal = 0
                AplicacaoTT = 0: AcTipo = ""
                For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
                '****************************************************************************************************************************
                GoSub GeraHead
                '****************************************************************************************************************************
                TblConsCol.MoveFirst
                While Not (TblConsCol.EOF)
                        Termometro.Value = Termometro.Value + 1
                        DoEvents
                        Produto = TblConsCol("Produto")
                        If OptContagem(0).Value = True Then
                           Quantidade = MVal(TblConsCol("Qtd01"))
                        Else
                            If TblConsCol("Qtd01") = TblConsCol("Qtd02") Then
                                Quantidade = MVal(TblConsCol("Qtd01"))
                            Else
                                Quantidade = MVal(TblConsCol("Qtd03"))
                            End If
                        End If
                        If Quantidade <> 0 Then
                          If OptCusto(0).Value = True Then
                              CustoFinal = VerificarCusto("CustoTransferencia", Produto, Empresa, DataCol)
                           Else
                                '****************************************************************************************************************************
                                Call VerEstoque("EstMovimento", Empresa, Produto, Format(DataCol, "DD/MM/YYYY"), "Final")
                                '****************************************************************************************************************************
                                CustoFinal = EstoqueFimUni
                           End If
                        Else
                           CustoFinal = 0
                        End If
                        '****************************************************************************************************************************
                        CustoTotal = Quantidade * CustoFinal
                        If Quantidade > 0 Then
                            Custo = CustoTotal / Quantidade
                        Else
                            Custo = 0
                        End If
                        GoSub GeraProduto
                        Me.Caption = "Gems : " + Registro + "     Produto : " + Produto
                        TblConsCol.MoveNext
                Wend
                '****************************************************************************************************************************
                GoSub GeraAplicacao
                '****************************************************************************************************************************
                Termometro.Value = Termometro.Max
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Unload Me
    Exit Sub
GeraHead:
        '************************************************************************************************************************
        '***************************************** HEAD GEMS ********************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        TipoGems = "5"
        EmpresaSaida = TxtEmpresa
        EmpresaEntrada = TxtEmpresa
        Pedido = ""
        Data = DataCol
        Documento = Format(DataCol, "DDMMYY")
        DocumentoEspecie = "RQ"
        DocumentoSerie = ""
        DocumentoData = TblWorkEmp("Data")
        '********************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '********************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + CnpjEmp + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DocumentoEmitente = TblCons("Codigo")
        DocumentoCnpjCpf = CnpjEmp
        Set TblCons = Nothing
        '********************************************************************************************************************
        Prazo = ""
        TipoMovimento = "777"
        Cfop = "0000"
        Ipi = ""
        Icms = ""
        SegFrete = ""
        Desconto = ""
        BaseIpi = ""
        BaseIcms = ""
        ValorContabil = ""
        ValorTotal = ""
        Aplicacao = ""
        Observacao = "GERADO ARQUIVO COLETOR REGISTRO " + RegistroCol + "  EM " + CStr(Format(Date, "DD/MM/YYYY") + " " + CStr(Time))
        UsuarioCadatro = UsuarioOracle
        FreteItem = ""
        FreteAliquota = ""
        DescontoItem = ""
        UsuarioCadastro = UsuarioOracle
        '************************************************************************************************************************
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + AspTip + EmpresaSaida + AspTip
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblEstGems("Registro")) Then
            Registro = EmpresaSaida + "000001"
        Else
            Registro = CStr(Val(TblEstGems("Registro")) + 1)
        End If
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        '***************************************** CADASTRO 1 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = CStr(Format(DataCol, "DDMMYY")): CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        '***************************************** CONTABIL 2 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        If IsNull(DocumentoData) Then DocumentoData = CStr(Format(DataCol, "DD/MM/YYYY"))
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "CFOP": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "A4"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '***************************************** PRODUTO 3 ********************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '***************************************** APLICACAO 4 ******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        '***************************************** PAGAR 5 **********************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM EstGems WHERE Registro = " + AspTip + Registro + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            Registro = CStr(Val(Registro) + 1)
            MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
        '************************************************************************************************************************
        SQL = " UPDATE EstContagem SET EfetivadoOk = " + MSqlStr("X") + "," + Chr(13)
        SQL = SQL + " GEMS = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " " + PLstSel("W", Lista, 10, "L", True, "Registro")
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsItem SET "
        SQL = SQL + " Total = NVL(Total,0)," + Chr(13)
        SQL = SQL + " DespAces = NVL(DespAces,0)," + Chr(13)
        SQL = SQL + " Desconto = NVL(Desconto,0)," + Chr(13)
        SQL = SQL + " Ipi = NVL(Ipi,0)" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        Return
GeraProduto:
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Embalagem," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " IPI," + Chr(13)
        SQL = SQL + " ICMS," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIPI," + Chr(13)
        SQL = SQL + " BaseICMS," + Chr(13)
        SQL = SQL + " Reducao," + Chr(13)
        SQL = SQL + " Custo," + Chr(13)
        SQL = SQL + " Etiqueta," + Chr(13)
        SQL = SQL + " Estoque)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
        SQL = SQL + MSqlStr("1") + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Custo): Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Quantidade) * MVal(Custo): Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Custo: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraAplicacao:
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If AplicacaoTT = 0 Then Return
        For A = 1 To 999
            If AplicacaoVr(A) <> 0 Then
                SQL = "SELECT Codigo FROM CadCCusto WHERE "
                SQL = SQL + "Referencia = " + AspTip + AplicacaoCC(A) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CCusto = TblCons("Codigo")
                Set TblCons = Nothing
                SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " CCusto ," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " Valor ," + Chr(13)
                SQL = SQL + " Fator ," + Chr(13)
                SQL = SQL + " Percentual)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
                SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A) / AplicacaoTT * 100: Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + MascRet + AspTip + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        AplicacaoTT = 0
        For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
        '********************************************************************************************************************
        Return
End Sub
Private Sub DifInventario()
    Dim Produto As String
    Dim Empresa As String
    Dim DataCol As String
    '****************************************************************************************************************************
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Empresa = TxtEmpresa
    RegistroCol = Left(Lista.List(Lista.ListIndex), 10)
    DataCol = Right(Lista.List(Lista.ListIndex), 10)
    '****************************************************************************************************************************
    SQL = "SELECT Registro  FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(Empresa) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " TipoMovimento IN ('778','779')" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " TipoGems IN('3','4')" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data = " + MSqlDat(DataCol)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Me.Hide
        MsgBox "Já existe a Gems de Dif.de Inventário : " + TblCons("Registro") + Chr(13) + Chr(13) + "   Para a empresa : " + Empresa + " na data " + DataCol, vbExclamation, "Atenção ! ! !"
        Me.Show
        'Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstContagemItem " + PLstSel("W", Lista, 10, "L", True, "Registro")
    Set TblConsCol = AbreTabela.SqlSELECT(SQL)
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblConsCol(0)
    Set TblConsCol = Nothing
    For Fase = 1 To 2
        '****************************************************************************************************************************
        Arquivo.BeginTrans
        '****************************************************************************************************************************
        SQL = "SELECT * FROM EstContagemItem " + PLstSel("W", Lista, 10, "L", True, "Registro")
        If Fase = 1 Then
            SQL = SQL + " AND Quantidade>Estoque"
        Else
           SQL = SQL + " AND Quantidade<Estoque"
        End If
        SQL = SQL + " ORDER BY Produto"
        Set TblConsCol = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCol.EOF) Then
                Quantidade = 0
                Custo = 0: CustoTotal = 0
                AplicacaoTT = 0: AcTipo = ""
                For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
                '********************************************************************************************************************
                GoSub GeraHead
                '********************************************************************************************************************
                TblConsCol.MoveFirst
                While Not (TblConsCol.EOF)
                        Termometro.Value = Termometro.Value + 1
                        DoEvents
                        Produto = TblConsCol("Produto")
                        Quantidade = Abs(MVal(TblConsCol("Estoque")) - MVal(TblConsCol("Quantidade")))
                        If Quantidade <> 0 Then
                           CustoFinal = VerificarCusto("CustoTransferencia", Produto, Empresa, DataCol)
                        Else
                           CustoFinal = 0
                        End If
                        '********************************************************************************************************************
                        CustoTotal = Quantidade * CustoFinal
                        If Quantidade > 0 Then
                            Custo = CustoTotal / Quantidade
                        Else
                            Custo = 0
                        End If
                        GoSub GeraProduto
                        Me.Caption = "Gems : " + Registro + "     Produto : " + Produto
                        TblConsCol.MoveNext
                Wend
                '********************************************************************************************************************
                GoSub GeraAplicacao
                '********************************************************************************************************************
                Termometro.Value = Termometro.Max
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Arquivo.CommitTrans
        '****************************************************************************************************************************
    Next Fase
    '****************************************************************************************************************************
    SQL = "UPDATE EstContagem SET EfetivadoOk = " + MSqlStr("X") + " " + PLstSel("W", Lista, 10, "L", True, "Registro")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Unload Me
    Exit Sub
GeraHead:
        '************************************************************************************************************************
        '***************************************** HEAD GEMS ********************************************************************
        '************************************************************************************************************************
        If Fase = 1 Then
            TipoGems = "3"
            EmpresaEntrada = TxtEmpresa
            EmpresaSaida = ""
            TipoMovimento = "778"
        Else
            TipoGems = "4"
            EmpresaEntrada = ""
            EmpresaSaida = TxtEmpresa
            TipoMovimento = "779"
        End If
        Pedido = ""
        Data = DataCol
        Documento = Format(DataCol, "DDMMYY")
        DocumentoEspecie = "RQ"
        DocumentoSerie = ""
        DocumentoData = TblWorkEmp("Data")
        '****************************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + CnpjEmp + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DocumentoEmitente = TblCons("Codigo")
        DocumentoCnpjCpf = CnpjEmp
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Prazo = ""
        Cfop = "0000"
        Ipi = ""
        Icms = ""
        SegFrete = ""
        Desconto = ""
        BaseIpi = ""
        BaseIcms = ""
        ValorContabil = ""
        ValorTotal = ""
        Aplicacao = ""
        Observacao = "GERADO ARQUIVO COLETOR REGISTRO " + RegistroCol + "  EM " + CStr(Format(Date, "DD/MM/YYYY") + " " + CStr(Time))
        UsuarioCadatro = UsuarioOracle
        FreteItem = ""
        FreteAliquota = ""
        DescontoItem = ""
        UsuarioCadastro = UsuarioOracle
        '****************************************************************************************************************************
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + AspTip + TxtEmpresa + AspTip
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblEstGems("Registro")) Then
            Registro = EmpresaSaida + "000001"
        Else
            Registro = CStr(Val(TblEstGems("Registro")) + 1)
        End If
        MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '***************************************** CADASTRO 1 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = CStr(Format(DataCol, "DDMMYY")): CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        '***************************************** CONTABIL 2 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        If IsNull(DocumentoData) Then DocumentoData = CStr(Format(DataCol, "DD/MM/YYYY"))
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "CFOP": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "A4"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '***************************************** PRODUTO 3 ********************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '***************************************** APLICACAO 4 ******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        '***************************************** PAGAR 5 **********************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM EstGems WHERE Registro = " + AspTip + Registro + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            Registro = CStr(Val(Registro) + 1)
            MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
        Return
GeraProduto:
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Embalagem," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " IPI," + Chr(13)
        SQL = SQL + " ICMS," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIPI," + Chr(13)
        SQL = SQL + " BaseICMS," + Chr(13)
        SQL = SQL + " Reducao," + Chr(13)
        SQL = SQL + " Custo," + Chr(13)
        SQL = SQL + " Etiqueta," + Chr(13)
        SQL = SQL + " Estoque)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
        SQL = SQL + MSqlStr("1") + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Quantidade) * MVal(Custo): Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Custo: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraAplicacao:
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If AplicacaoTT = 0 Then Return
        For A = 1 To 999
            If AplicacaoVr(A) <> 0 Then
                SQL = "SELECT Codigo FROM CadCCusto WHERE "
                SQL = SQL + "Referencia = " + AspTip + AplicacaoCC(A) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CCusto = TblCons("Codigo")
                Set TblCons = Nothing
                SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " CCusto ," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " Valor ," + Chr(13)
                SQL = SQL + " Fator ," + Chr(13)
                SQL = SQL + " Percentual)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
                SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A) / AplicacaoTT * 100: Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + MascRet + AspTip + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        AplicacaoTT = 0
        For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
        '********************************************************************************************************************
        Return
End Sub

Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
