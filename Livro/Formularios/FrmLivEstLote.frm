VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivEstLote 
   Caption         =   "Movimentações"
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
   Icon            =   "FrmLivEstLote.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   11355
      Begin VB.CommandButton CmdInventario 
         Height          =   1200
         Left            =   3800
         Picture         =   "FrmLivEstLote.frx":06EA
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Manutenção de Arquivos de Inventários"
         Top             =   5000
         Width           =   3700
      End
      Begin VB.Frame Frame5 
         Height          =   705
         Left            =   3800
         TabIndex        =   19
         Top             =   390
         Width           =   6500
         Begin VB.OptionButton OptSel 
            Caption         =   "Movimentos Mensais"
            Height          =   255
            Index           =   1
            Left            =   3300
            TabIndex        =   21
            Top             =   300
            Value           =   -1  'True
            Width           =   2685
         End
         Begin VB.OptionButton OptSel 
            Caption         =   "Inventário"
            Height          =   255
            Index           =   0
            Left            =   1050
            TabIndex        =   20
            Top             =   300
            Width           =   1755
         End
      End
      Begin VB.Frame FraMes 
         Caption         =   "Demais Periodos"
         Height          =   1500
         Left            =   3800
         TabIndex        =   15
         Top             =   3000
         Width           =   6500
         Begin VB.OptionButton OptRegs 
            Caption         =   "Reprocessar o Mês Todo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   225
            Index           =   1
            Left            =   3870
            TabIndex        =   24
            Top             =   1200
            Visible         =   0   'False
            Width           =   2475
         End
         Begin VB.OptionButton OptRegs 
            Caption         =   "Apenas não processados"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   225
            Index           =   0
            Left            =   810
            TabIndex        =   23
            Top             =   1200
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   2565
         End
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Importação Movimentos de Gems"
            Height          =   345
            Index           =   5
            Left            =   1500
            TabIndex        =   18
            Top             =   900
            Width           =   4515
         End
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Geração das Gems Venda Ecf Concatena"
            Height          =   345
            Index           =   3
            Left            =   1500
            TabIndex        =   17
            Top             =   300
            Width           =   4515
         End
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Geração das Gems Venda Pedido Concatena"
            Height          =   345
            Index           =   4
            Left            =   1500
            TabIndex        =   16
            Top             =   600
            Width           =   4515
         End
      End
      Begin VB.Frame FraInventario 
         Caption         =   "Somente para o  Ultimo dia do Período Inicial"
         Height          =   1500
         Left            =   3800
         TabIndex        =   11
         Top             =   1320
         Width           =   6500
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Importação do Inventário do ERP"
            ForeColor       =   &H00C0C0C0&
            Height          =   345
            Index           =   0
            Left            =   1500
            TabIndex        =   14
            Top             =   300
            Width           =   2835
         End
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Geração das Gems de Inventário"
            ForeColor       =   &H00C0C0C0&
            Height          =   345
            Index           =   1
            Left            =   1500
            TabIndex        =   13
            Top             =   600
            Width           =   2835
         End
         Begin VB.CheckBox ChkOpt 
            Caption         =   "Importação Movimentos de Gems  Somente Inventário marcando demais Gems como Efetivado"
            ForeColor       =   &H00C0C0C0&
            Height          =   495
            Index           =   2
            Left            =   1500
            TabIndex        =   12
            Top             =   900
            Width           =   4185
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   1200
         Left            =   7500
         Picture         =   "FrmLivEstLote.frx":0DD4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5000
         Width           =   3700
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   1200
         Left            =   100
         Picture         =   "FrmLivEstLote.frx":10DE
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5000
         Width           =   3700
      End
      Begin VB.Frame Frame2 
         Height          =   3225
         Left            =   270
         TabIndex        =   1
         Top             =   300
         Width           =   2700
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   2700
            Left            =   45
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   3
            Top             =   420
            Width           =   2600
         End
         Begin VB.CheckBox ChkTodosEmpresa 
            Caption         =   "Check1"
            Height          =   210
            Left            =   90
            TabIndex        =   2
            Top             =   180
            Width           =   200
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   4
            Top             =   150
            Width           =   2600
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   855
         Left            =   270
         TabIndex        =   5
         Top             =   3600
         Width           =   2700
         _Version        =   65536
         _ExtentX        =   4762
         _ExtentY        =   1508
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   60
            MaxLength       =   7
            TabIndex        =   7
            Top             =   420
            Width           =   1300
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1370
            MaxLength       =   7
            TabIndex        =   6
            Top             =   420
            Width           =   1300
         End
         Begin VB.Label LblPeriodo 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "Período"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   8
            Top             =   150
            Width           =   2600
         End
      End
   End
End
Attribute VB_Name = "FrmLivEstLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '******************************************************************************************
    TxtDatMin = Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDatMax = Format(TblWorkEmp("Data"), "MM/YYYY")
    '******************************************************************************************
    CarregaEmpresa
    FraInventario.Enabled = False
End Sub
Private Sub CarregaEmpresa()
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
    For ALoop = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(ALoop), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(ALoop) = True
           ListaEmpresa.ListIndex = -1
           ListaEmpresa.TopIndex = ALoop
           Exit For
        End If
    Next ALoop
End Sub
Private Sub ChkOpt_Click(Index As Integer)
    If ChkOpt(3).Value = 1 Or ChkOpt(4).Value = 1 Then
       OptRegs(0).Visible = True
       OptRegs(1).Visible = True
    Else
       OptRegs(0).Visible = False
       OptRegs(1).Visible = False
    End If
End Sub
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
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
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
    MascTip = "##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
End Sub
Private Sub ChkTodosEmpresa_Click()
    ListaEmpresa.Visible = False
    If ChkTodosEmpresa.Value = 1 Then
        For ALoop = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoop) = False
        Next ALoop
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.Visible = True
End Sub
Private Sub OptSel_Click(Index As Integer)
    If Index = 0 Then
        FraInventario.Enabled = True
        FraMes.Enabled = False
        ChkOpt(3).Value = 0
        ChkOpt(4).Value = 0
        ChkOpt(5).Value = 0
        ChkOpt(0).ForeColor = &H80000012
        ChkOpt(1).ForeColor = &H80000012
        ChkOpt(2).ForeColor = &H80000012
        ChkOpt(3).ForeColor = &HC0C0C0
        ChkOpt(4).ForeColor = &HC0C0C0
        ChkOpt(5).ForeColor = &HC0C0C0

    Else
        FraInventario.Enabled = False
        FraMes.Enabled = True
        ChkOpt(0).Value = 0
        ChkOpt(1).Value = 0
        ChkOpt(2).Value = 0
        ChkOpt(0).ForeColor = &HC0C0C0
        ChkOpt(1).ForeColor = &HC0C0C0
        ChkOpt(2).ForeColor = &HC0C0C0
        ChkOpt(3).ForeColor = &H80000012
        ChkOpt(4).ForeColor = &H80000012
        ChkOpt(5).ForeColor = &H80000012
    End If

End Sub
Private Sub CmdImpOK_Click()
    If ChkOpt(0).Value = 0 And ChkOpt(1).Value = 0 And ChkOpt(2).Value = 0 And ChkOpt(3).Value = 0 And ChkOpt(4).Value = 0 And ChkOpt(5).Value = 0 Then
        MsgBox "Selecione pelo menos um Flag", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '*************************************************************************************************************
    EmpresaStart = TblWorkEmp("Empresa")
    DataStart = TblWorkEmp("Data")
    '*************************************************************************************************************
    MesBaseIni = Left(TxtDatMin, 2) + Right(TxtDatMin, 2)
    MesBaseFin = Left(TxtDatMax, 2) + Right(TxtDatMax, 2)
    CmdImpOK.Enabled = False
    For Loop_Empresa = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(Loop_Empresa) = True Then
            MesBase = MesBaseIni
            While Not (Right(MesBase, 2) + Left(MesBase, 2) > Right(MesBaseFin, 2) + Left(MesBaseFin, 2))
                EmpresaBase = Left(ListaEmpresa.List(Loop_Empresa), 2)
                DataBase = MDataUlt(MesBase)
                '*************************************************************************************************************
                SQL = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBase)
                Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
                Fantasia = TblCadEmpresa("Fantasia")
                Set TblCadEmpresa = Nothing
                '*************************************************************************************************************
                SQL = " UPDATE WorkEmp SET" + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(EmpresaBase) + "," + Chr(13)
                SQL = SQL + " Fantasia = " + MSqlStr(Fantasia) + "," + Chr(13)
                SQL = SQL + " Data    = " + MSqlDat(DataBase)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = "SELECT * FROM WorkEmp"
                Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
                '*************************************************************************************************************
                MDIForm1.LblData = CStr(Format(DataBase, "DD/MM/YY"))
                MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
                '*************************************************************************************************************
                Me.Hide
                '*************************************************************************************************************
                On Error Resume Next
                If ChkOpt(0).Value = 1 And MesBase = MesBaseIni Then
                    '******************************************************************************************************
                    SQL = "SELECT ChaveRegistro  FROM  " + CaminhoSistemaTerceiros + ".VI_SL_InVentario" + Link + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TblWorkEmp("Empresa"))) + Chr(13)
                    SQL = SQL + " AND   Data    = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
                    If TblLivEstInv.EOF Then
                       MsgBox "Não Existe Inventário para esta empresa nesta data", vbExclamation, "Atenção !!!"
                       Set TblLivEstInv = Nothing
                       CmdImpOK.Enabled = True
                       Exit Sub
                    End If
                    Set TblLivEstInv = Nothing
                   '******************************************************************************************************
                   Transfer = UCase("LivEstLote_GeraInventario")
                   FrmLivEstInv.Show
                End If
                '*************************************************************************************************************
                If ChkOpt(1).Value = 1 And MesBase = MesBaseIni Then
                   Transfer = UCase("LivEstLote_GeraGemsInventario")
                   FrmLivEstInv.Show
                End If
                '*************************************************************************************************************
                If ChkOpt(2).Value = 1 And MesBase = MesBaseIni Then
                   Transfer = UCase("LivEstLote_EfetivaGemsInventario")
                   FrmLivEstGemsEfetEstoque.Show
                End If
                '*************************************************************************************************************
                If ChkOpt(3).Value = 1 Then
                    If OptRegs(1).Value = True Then
                        SQL = " DELETE LivEstMovimento  WHERE Gems     IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsItem      WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsFiscais   WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsPagar     WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsAplicacao WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsDesc      WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGems          WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'MR' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " UPDATE VendaEcf SET GemsOk = NULL WHERE Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase)
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Transfer = UCase("LivEstLote_GeraEcf")
                   FrmLivVendaEcfGemsTxSd.Show
                End If
                '*************************************************************************************************************
                If ChkOpt(4).Value = 1 Then
                   If OptRegs(1).Value = True Then
                        SQL = " DELETE LivEstMovimento  WHERE Gems     IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsItem      WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsFiscais   WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsPagar     WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsAplicacao WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGemsDesc      WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " DELETE EstGems          WHERE Registro IN (SELECT Registro FROM EstGems WHERE TipoGems = '7' AND DocumentoEspecie = 'NF' AND Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        SQL = " UPDATE VendaPedido SET Gems = NULL,GemsOk = NULL WHERE DataPedido " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + " AND Empresa = " + MSqlStr(EmpresaBase)
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Transfer = UCase("LivEstLote_GeraPedido")
                   FrmLivVendaPedGemsTxSd.Show
                   Transfer = UCase("LivEstLote_GeraPedido")
                   FrmLivVendaPedGemsTxSdII.Show
                End If
                '*************************************************************************************************************
                If ChkOpt(5).Value = 1 And MesBase = MesBaseIni Then
                   Transfer = UCase("LivEstLote_EfetivaGems")
                   FrmLivEstGemsEfetEstoque.Show
                End If
                '*************************************************************************************************************
                MesBase = MDataPrx(MesBase)
                '*************************************************************************************************************
            Wend
        End If
    Next Loop_Empresa
    '*************************************************************************************************************
    SQL = " SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaStart)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    Fantasia = TblCadEmpresa("Fantasia")
    Set TblCadEmpresa = Nothing
    '*************************************************************************************************************
    SQL = " UPDATE WorkEmp SET" + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(EmpresaStart) + "," + Chr(13)
    SQL = SQL + " Fantasia = " + MSqlStr(Fantasia) + "," + Chr(13)
    SQL = SQL + " Data    = " + MSqlDat(DataStart)
    AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************************************
    SQL = "SELECT * FROM WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    '*************************************************************************************************************
    MDIForm1.LblData = CStr(Format(DataBase, "DD/MM/YY"))
    MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
    '*************************************************************************************************************
    Me.Hide
    MsgBox "Finalizado com sucesso !!!", , Me.Caption
    Me.Show
    CmdImpOK.Enabled = True
End Sub
Private Sub CmdInventario_Click()
    FrmLivEstInv.Show
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


