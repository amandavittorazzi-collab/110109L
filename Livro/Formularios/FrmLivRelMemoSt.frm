VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelMemoSt 
   Caption         =   "Relatório da Memória de Cálculo ST (Base Dados Superus)"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmLivRelMemoSt.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6315
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      Begin VB.CheckBox ChkTodosEmp 
         Caption         =   "Check1"
         Height          =   225
         Left            =   2380
         TabIndex        =   3
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   1580
         Width           =   180
      End
      Begin VB.ListBox ListaEmpresa 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1500
         Left            =   2340
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   1815
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   5280
         TabIndex        =   10
         Top             =   4950
         Width           =   1500
      End
      Begin VB.CommandButton CmdFiltrar 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   2130
         TabIndex        =   9
         Top             =   4950
         Width           =   1500
      End
      Begin VB.TextBox TxtDatMax 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4830
         MaxLength       =   10
         TabIndex        =   8
         Top             =   3750
         Width           =   1200
      End
      Begin VB.TextBox TxtDatMin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3420
         MaxLength       =   10
         TabIndex        =   6
         Top             =   3750
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   4380
         Top             =   4650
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
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   2340
         TabIndex        =   2
         Top             =   1560
         Width           =   4995
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2025
         Left            =   8220
         Picture         =   "FrmLivRelMemoSt.frx":08CA
         Stretch         =   -1  'True
         Top             =   2100
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Relatório da Memória de Cálculo ST (Base Dados Superus)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1350
         TabIndex        =   1
         Top             =   690
         Width           =   7545
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   4680
         TabIndex        =   7
         Top             =   3750
         Width           =   120
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2910
         TabIndex        =   5
         Top             =   3750
         Width           =   435
      End
   End
End
Attribute VB_Name = "FrmLivRelMemoSt"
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
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
       ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
       TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosEmp_Click()
    If ChkTodosEmp.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
End Sub
Private Sub CmdFiltrar_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
    SQL = SQL + MSqlStr("PERIODO : " + TxtDatMin + " A " + TxtDatMax) + " AS Periodo FROM DUAL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelMemoStRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelMemoStRel AS" + Chr(13)
    SQL = SQL + " SELECT Vc.Codigo AS Empresa  " + Chr(13)
    SQL = SQL + "       ,En.Codigo" + Chr(13)
    SQL = SQL + "       ,Pe.Nome" + Chr(13)
    SQL = SQL + "       ,Pe.Estado" + Chr(13)
    SQL = SQL + "       ,En.NumeroNota" + Chr(13)
    SQL = SQL + "       ,En.DataEntrada" + Chr(13)
    SQL = SQL + "       ,En.DataEmissao" + Chr(13)
    SQL = SQL + "       ,It.Cfop" + Chr(13)
    SQL = SQL + "       ,It.Codigo AS Produto" + Chr(13)
    SQL = SQL + "       ,Pr.Nome AS DescProduto" + Chr(13)
    SQL = SQL + "       ,Ncm.Nome AS Ncm" + Chr(13)
    SQL = SQL + "       ,It.Quantidade * Ean.Quantidade AS Quantidade" + Chr(13)
    SQL = SQL + "       ,St.ValorUnitario" + Chr(13)
    SQL = SQL + "       ,St.ValorTotalProduto" + Chr(13)
    SQL = SQL + "       ,St.ValorTotalNf" + Chr(13)
    SQL = SQL + "       ,It.AliquotaIcmsSt" + Chr(13)
    SQL = SQL + "       ,It.ReducaoEntrada" + Chr(13)
    SQL = SQL + "       ,It.ReducaoSaida" + Chr(13)
    SQL = SQL + "       ,Pri.FiguraFiscal AS ChaveFigura" + Chr(13)
    SQL = SQL + "       ,St.Pauta" + Chr(13)
    SQL = SQL + "       ,St.Margem" + Chr(13)
    SQL = SQL + "       ,St.ValorIpi" + Chr(13)
    SQL = SQL + "       ,St.BasEst" + Chr(13)
    SQL = SQL + "       ,St.IcmsDebito" + Chr(13)
    SQL = SQL + "       ,St.IcmsCredito" + Chr(13)
    SQL = SQL + "       ,St.IcmsSt Vr_St_Recolher" + Chr(13)
    SQL = SQL + "   FROM " + CaminhoSistemaTerceiros + ".Entradas_MemoriaCalculoSt St" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Entradas_Itens            It" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Entradas                  En" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Pessoas                   Pe" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Produtos                  Pr" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Produtos_Impostos         Pri" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Classificacao             Ncm" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Produtos_Ean              Ean" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Loja                      L" + Chr(13)
    SQL = SQL + "       ,vinculoempresa            Vc" + Chr(13)
    SQL = SQL + "  WHERE St.ChaveEntrada = En.Chave" + Chr(13)
    SQL = SQL + "    AND ST.Codigo = it.codigo" + Chr(13)
    SQL = SQL + "    AND It.ChaveEntrada = En.Chave" + Chr(13)
    SQL = SQL + "    AND Pe.Codigo = En.Codigo" + Chr(13)
    SQL = SQL + "    AND It.Codigo = Pr.Codigo" + Chr(13)
    SQL = SQL + "    AND Pri.Codigo = Pr.Codigo" + Chr(13)
    SQL = SQL + "    AND St.Quantidade = It.Quantidade" + Chr(13)
    SQL = SQL + "    AND Ncm.Codigo = Pri.Classificacao" + Chr(13)
    SQL = SQL + "    AND En.Status = 'S' " + Chr(13)
    SQL = SQL + "    AND Pri.Loja = En.Loja" + Chr(13)
    SQL = SQL + "    AND Pri.codigo = it.codigo" + Chr(13)
    SQL = SQL + "    AND Ean.Chave = It.Embalagem" + Chr(13)
    SQL = SQL + "    AND En.Loja = L.Codigo"
    SQL = SQL + "    AND Vc.Empresa = L.NumeroLoja"
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Vc.Codigo") + Chr(13)
    SQL = SQL + "    AND En.DataEntrada BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
   'SQL = SQL + "    AND (SUBSTR(it.cfop, 2, 3) <> '910'  OR  (SUBSTR(it.cfop, 2, 3) <> '910' AND St.IcmsSt <>0))" + Chr(13)
    SQL = SQL + "    AND St.IcmsSt > 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivRelMemoSt.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivRelMemoSt.rpt") Then
        '************************************************************************************************************************
        Sql_LivRelMemoSt
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivRelMemoSt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Empresa," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Codigo," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Nome," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Estado," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.NumeroNota," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Cfop," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Produto," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.DescProduto," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Ncm," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ValorUnitario," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ValorTotalProduto," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ValorTotalNf," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.AliquotaIcmsSt," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ReducaoEntrada," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ReducaoSaida," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ChaveFigura," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Pauta," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Margem," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.ValorIpi," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.BaseSt," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.IcmsDebIto," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.IcmsCredito," + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Vr_St_Recolher," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivRelMemostRel LivRelMemostRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivRelMemostRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivRelMemostRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivRelMemostRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivRelMemostRel.Empresa ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}":  Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


