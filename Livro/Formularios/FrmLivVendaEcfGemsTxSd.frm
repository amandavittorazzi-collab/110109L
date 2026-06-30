VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivVendaEcfGemsTxSd 
   Caption         =   "Exportação de Vendas Ecf para as GEMS"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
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
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin MSComctlLib.Slider Slider1 
         Height          =   30
         Left            =   8040
         TabIndex        =   14
         Top             =   1770
         Width           =   30
         _ExtentX        =   53
         _ExtentY        =   53
         _Version        =   393216
      End
      Begin VB.Frame FraEcf 
         Height          =   2505
         Left            =   1260
         TabIndex        =   11
         Top             =   1320
         Width           =   3255
         Begin VB.ListBox ListaEcf 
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
            Height          =   2040
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   390
            Width           =   3135
         End
         Begin VB.Label Label1 
            BackColor       =   &H8000000D&
            Caption         =   " REG. ECF      GEMS GEREN"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   13
            Top             =   180
            Width           =   3135
         End
      End
      Begin VB.CommandButton CmdTeste 
         Caption         =   "&Não Efetivados"
         Height          =   1000
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5100
         Width           =   2600
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir a Gems e Desefetivar"
         Height          =   1000
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   5100
         Width           =   2600
      End
      Begin VB.ListBox ListaEmpresa 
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
         Height          =   1620
         Left            =   6400
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   1700
         Width           =   4695
      End
      Begin VB.CommandButton CmdTodas 
         Caption         =   "Selecionar Todas"
         Height          =   435
         Left            =   6400
         TabIndex        =   8
         Top             =   3540
         Width           =   4725
      End
      Begin VB.CheckBox ChkTipo 
         Caption         =   "Gerênciais              TIPO  8"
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
         Height          =   435
         Index           =   1
         Left            =   6630
         TabIndex        =   3
         Top             =   4000
         Width           =   4000
      End
      Begin VB.CheckBox ChkTipo 
         Caption         =   "Normais                  TIPO  7"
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
         Height          =   435
         Index           =   0
         Left            =   1170
         TabIndex        =   2
         Top             =   4000
         Value           =   1  'Checked
         Width           =   4000
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Efetivar"
         Height          =   1000
         Left            =   330
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5100
         Width           =   2600
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   8610
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   5100
         Width           =   2600
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   360
         Top             =   4680
         Width           =   10815
         _ExtentX        =   19076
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
         Picture         =   "FrmLivVendaEcfGemsTxSd.frx":0000
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label Label5 
         BackColor       =   &H8000000D&
         Caption         =   "   EMPRESAS         GEMS GER        DATA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   6405
         TabIndex        =   10
         Top             =   1455
         Width           =   4695
      End
      Begin VB.Image Image3 
         BorderStyle     =   1  'Fixed Single
         Height          =   2505
         Left            =   1290
         Stretch         =   -1  'True
         Top             =   1350
         Width           =   3195
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   795
         Left            =   10290
         Stretch         =   -1  'True
         Top             =   350
         Width           =   795
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   795
         Left            =   240
         Stretch         =   -1  'True
         Top             =   350
         Width           =   795
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Caption         =   "Este modulo exporta para as  GEMS as VENDAS BASE ECF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   690
         Left            =   3120
         TabIndex        =   1
         Top             =   350
         Width           =   5115
      End
   End
End
Attribute VB_Name = "FrmLivVendaEcfGemsTxSd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    If EmpresaFixa <> "00" Then ChkTipo(0).Visible = False: ChkTipo(1).Visible = False
    CmdImpOk.Enabled = False
    CmdExcluir.Enabled = False
    CmdImpCancel.Enabled = False
    FraEcf.Visible = False
    If IntegracaoTerceiros = True Then
       ChkTipo(0).Visible = False
       ChkTipo(1).Visible = False
    End If
    Me.Show
    DoEvents
    Call SqlLdrExist
    CarregaEmpresa
    If Transfer = UCase("LivEstLote_GeraEcf") Then
        CmdTodas_Click
        CmdImpOk_Click
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub ChkTipo_Click(Index As Integer)
    CarregaEmpresa
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT E.Codigo,E.Fantasia,V.Data,NVL(V.GemsOk,' ') AS GemsOk,NVL(V.GemsGerencialOk,' ') AS GemsGerencialOk"
    SQL = SQL + " FROM CadEmpresa E,VendaEcf V,VendaEcfProd I" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = V.Empresa" + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    If EmpresaFixa <> "00" Or Transfer = UCase("LivEstLote_GeraEcf") Then
       SQL = SQL + " AND   V.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    End If
    SQL = SQL + " AND   GemsOk IS NULL " + Chr(13)
    SQL = SQL + " AND   V.ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   V.CanceladoOk IS NULL " + Chr(13)
    SQL = SQL + " AND   V.Data BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " GROUP BY E.Codigo,E.Fantasia,V.Data,NVL(V.GemsOk,' '),NVL(V.GemsGerencialOk,' ')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(15), 15) + " " + TblCons("GemsOk") + "    " + TblCons("GemsGerencialOk")) + "      " + Format(TblCons("Data"), "DD/MM/YY")
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
    '****************************************************************************************************************************
    CmdExcluir.Enabled = True
    CmdImpCancel.Enabled = True
    '****************************************************************************************************************************
    FraEcf.Visible = False
    Screen.MousePointer = 0
End Sub
Private Sub CmdTodas_Click()
    FraEcf.Visible = False
    For A = 0 To ListaEmpresa.ListCount - 1
        If CmdTodas.Caption = "Selecionar Todas" Then
           ListaEmpresa.Selected(A) = True
        Else
           ListaEmpresa.Selected(A) = False
        End If
    Next A
    ListaEmpresa.TopIndex = 0
    If CmdTodas.Caption = "Selecionar Todas" Then
       CmdTodas.Caption = "Desmarcar Todas"
    Else
       CmdTodas.Caption = "Selecionar Todas"
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
End Sub
Private Sub ListaEmpresa_Click()
    If ListaEmpresa.ListIndex < 0 Then Exit Sub
    If PLstCount(ListaEmpresa) <> 0 Then
       CmdImpOk.Enabled = True
    Else
       CmdImpOk.Enabled = False
    End If
    FraEcf.Visible = True
    DoEvents
    '************************************************************************************************************************
    EmpCod = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
    Docs = MFormat(Right(ListaEmpresa.List(ListaEmpresa.ListIndex), 8), "{######}")
    Dats = Right(ListaEmpresa.List(ListaEmpresa.ListIndex), 8)
    '************************************************************************************************************************
    ListaEcf.Clear
    '************************************************************************************************************************
    SQL = "SELECT V.Registro,NVL(V.GemsOk,' ') AS GemsOk,NVL(V.GemsGerencialOk,' ') AS GemsGerencialOk" + Chr(13)
    SQL = SQL + " FROM  VendaEcf V,VendaEcfProd I" + Chr(13)
    SQL = SQL + " WHERE V.Empresa  = " + MSqlStr(EmpCod) + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.GemsOk IS NULL " + Chr(13)
    SQL = SQL + " AND   V.ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   V.CanceladoOk IS NULL " + Chr(13)
    SQL = SQL + " AND   V.Data = " + MsqlDat(Dats) + Chr(13)
    SQL = SQL + " GROUP BY V.Registro,NVL(V.GemsOk,' '),NVL(V.GemsGerencialOk,' ')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            ListaEcf.AddItem (TblCons("Registro") + "      " + TblCons("GemsGerencialOk") + "  " + TblCons("GemsGerencialOk"))
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    If ListaEmpresa.ListIndex < 0 Then Exit Sub
    If ListaEmpresa.Selected(ListaEmpresa.ListIndex) = False Then Exit Sub
    '************************************************************************************************************************
    SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpCod)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Cnpj = TblCons("Cnpj")
    Set TblCons = Nothing
    '************************************************************************************************************************
    SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Fornecedor = TblCons("Codigo")
    Set TblCons = Nothing
    '********************************************************************************************************************
    SQL = "SELECT Registro,DocumentoEmitente FROM EstGems " + Chr(13)
    If ChkTipo(0).Value = 1 Then
       SQL = SQL + " WHERE TipoGems = " + MSqlStr("7") + Chr(13)
    Else
       SQL = SQL + " WHERE TipoGems = " + MSqlStr("8") + Chr(13)
    End If
    SQL = SQL + " AND   Empresa  = " + MSqlStr(EmpCod) + Chr(13)
    SQL = SQL + " AND   TipoMovimento = " + MSqlStr("001") + Chr(13)
    SQL = SQL + " AND   Documento = " + MSqlStr(Docs) + Chr(13)
    SQL = SQL + " AND   DocumentoEspecie = " + MSqlStr("MR") + Chr(13)
    SQL = SQL + " AND   DocumentoData = " + MsqlDat(Dats) + Chr(13)
    SQL = SQL + " AND   DocumentoEmitente IN (" + MSqlStr(Fornecedor) + "," + MSqlStr("00000-0") + ")"
    Set TblConsExist = AbreTabela.SqlSELECT(SQL)
    '************************************************************************************************************************
    If Not (TblConsExist.EOF) Then
        Ms = "JÁ EXISTE A GEMS  [ " + TblConsExist("Registro") + " ]   PARA ESTA SELEÇÃO" + Chr(13) + Chr(13)
        Ms = Ms + "Empresa :       " + EmpCod + "               Documento : " + Docs + Chr(13) + "Data  : " + Dats + "            Emitente      : " + TblConsExist("DocumentoEmitente")
        '************************************************************************************************************************
        Registro = TblConsExist("Registro")
        '************************************************************************************************************************
        If IntegracaoTerceiros = False Then
            Me.Hide
            MsgBox Ms, vbExclamation, "Atenção  ! ! !"
            Me.Show: DoEvents
        Else
            Set TblConsExist = Nothing
            Me.Hide
            Ms = Ms + Chr(13) + Chr(13) + "DESEJA EXCLUI-LO AGORA PARA CARREGAR NOVAMENTE ?"
            Msg = MsgBox(Ms, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
            Me.Show: DoEvents
            If Msg = vbNo Then
               Set TblConsExist = Nothing
               Exit Sub
            Else
                '************************************************************************************************************************
                Screen.MousePointer = vbHourglass
                '************************************************************************************************************************
                '***************************************** ESTGEMSDESCONTO **************************************************************
                '************************************************************************************************************************
                SQL = " DELETE EstGemsDesc " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** LivEstMovimento *****************************************************************
                '************************************************************************************************************************
                SQL = " DELETE LivEstMovimento " + Chr(13)
                SQL = SQL + " WHERE Gems = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** PRODUTO **********************************************************************
                '************************************************************************************************************************
                SQL = "DELETE EstGemsItem WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** APLICACAO ********************************************************************
                '************************************************************************************************************************
                SQL = "DELETE EstGemsAplicacao WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** PAGAR ************************************************************************
                '************************************************************************************************************************
                SQL = "DELETE EstGemsPagar WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** FISCAIS **********************************************************************
                '************************************************************************************************************************
                SQL = "DELETE EstGemsFiscais WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                '***************************************** HEARD ************************************************************************
                '************************************************************************************************************************
                SQL = "DELETE EstGems WHERE Registro = " + MSqlStr(PFormat(Registro, "########"))
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                Screen.MousePointer = 0
            End If
        End If
        '************************************************************************************************************************
        ListaEmpresa.Selected(ListaEmpresa.ListIndex) = False
    End If
    Set TblConsExist = Nothing
    '************************************************************************************************************************
End Sub
Private Sub CmdExcluir_Click()
   FraEcf.Visible = False
   CmdImpOk.Enabled = False
   CmdExcluir.Enabled = False
   CmdTeste.Enabled = False
   CmdImpOk.Enabled = False
   DoEvents
   If ChkTipo(0).Value = 0 And ChkTipo(1).Value = 0 Then Exit Sub
   Me.Hide
   Msg = MsgBox(" DESEJA DESMARCAR A EFETIVAÇÃO E EXCLUIR " + Chr(13) + "   A GEMS DE " + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + " DA EMPRESA : " + TblWorkEmp("Empresa") + Chr(13) + Chr(13) + "CASO NÃO ESTEJA EFETIVADA NO ESTOQUES ???" + Chr(13) + Chr(13), vbQuestion + vbYesNo, "Atenção !!!")
   Me.Show: DoEvents
   If Msg = vbYes Then
        If ChkTipo(0).Value = 1 And ChkTipo(1).Value = 0 Then Sel = MSqlStr("7")
        If ChkTipo(0).Value = 0 And ChkTipo(1).Value = 1 Then Sel = MSqlStr("8")
        If ChkTipo(0).Value = 1 And ChkTipo(1).Value = 1 Then Sel = MSqlStr("7") + "," + MSqlStr("8")
        '****************************************************************************************************************************
        SQL = " SELECT COUNT(*) FROM EstGems "
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data  = " + MsqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   EstoqueOk IS NULL " + Chr(13)
        SQL = SQL + " AND   TipoGems IN (" + Sel + ")"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
           Me.Hide
           MsgBox "NÃO EXISTEM GEMS DESETIVADAS A SEREM EXCLUIDAS , FAVOR DESEFETIVA-LAS", vbExclamation, "Atenção ! ! !"
           Me.Show: DoEvents
           Exit Sub
        End If
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = "UPDATE VendaEcf SET" + Chr(13)
        If ChkTipo(0).Value = 1 And ChkTipo(1).Value = 0 Then SQL = SQL + " GemsOk = NULL " + Chr(13)
        If ChkTipo(0).Value = 0 And ChkTipo(1).Value = 1 Then SQL = SQL + " GemsGerencialOk = NULL " + Chr(13)
        If ChkTipo(0).Value = 1 And ChkTipo(1).Value = 1 Then SQL = SQL + " GemsOk = NULL , GemsGerencialOk = NULL" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data  = " + MsqlDat(TblWorkEmp("Data"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Filtro"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Filtro AS" + Chr(13)
        SQL = SQL + " SELECT Registro FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data  = " + MsqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   EstoqueOk IS NULL " + Chr(13)
        SQL = SQL + " AND   TipoGems IN (" + Sel + ")"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE EstgemsAplicacao WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Filtro)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE EstgemsPagar WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Filtro)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE EstgemsFiscais WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Filtro)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE EstgemsItem WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Filtro)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE Estgems WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Filtro)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
    End If
End Sub
Private Sub CmdImpOk_Click()
    Dim DataBase As String
    Dim Produto As String
    Dim Fornecedor As String
    Dim Decreto As String
    Dim Quantidade As Double
    '****************************************************************************************************************************
    Dim SqlLdrBuf As Integer
    Dim SqlLdrCpo As String
    Dim SqlLdrCol As Integer
    '****************************************************************************************************************************
    FraEcf.Visible = False
    CmdImpOk.Enabled = False
    CmdExcluir.Enabled = False
    CmdTeste.Enabled = False
    CmdImpCancel.Enabled = False
    ChkTipo(0).Enabled = False
    ChkTipo(1).Enabled = False
    DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    For Empr = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(Empr) = True Then
            '************************************************************************************************************************
            EmpCod = Left(ListaEmpresa.List(Empr), 2)
            Docs = MFormat(Right(ListaEmpresa.List(Empr), 8), "{######}")
            Dats = Right(ListaEmpresa.List(Empr), 8)
            '****************************************************************************************************************************
            If ChkTipo(0).Value = 1 Then
                '************************************************************************************************************************
                Screen.MousePointer = vbHourglass
                '************************************************************************************************************************
'                If LogLivro = False Then
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                    '************************************************************************************************************************
'                    If RegistroPadrao = True Then
'                        SQL = " SELECT Registro " + Chr(13)
'                        SQL = SQL + " FROM ( " + Chr(13)
'                        SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                        SQL = SQL + "  MINUS" + Chr(13)
'                        SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                        SQL = SQL + "  )" + Chr(13)
'                        SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                        Registro = TblEstGems("Registro")
'                        Set TblEstGems = Nothing
'                    End If
'                Else
                    SQL = " SELECT Linner.EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                    
                    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                    Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
                    Set TblEstGems = Nothing
'                End If
                '************************************************************************************************************************
                Registro = PFormat(Registro, "########")
                '************************************************************************************************************************
                SQL = "SELECT Data FROM VendaEcf" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                SQL = SQL + " AND   GemsOk IS NULL " + Chr(13)
                SQL = SQL + " AND   ConferidoOk IS NOT NULL " + Chr(13)
                SQL = SQL + " AND   CanceladoOk IS NULL " + Chr(13)
                SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfProd)" + Chr(13)
                SQL = SQL + " AND   Data = " + MsqlDat(Dats) + Chr(13)
                SQL = SQL + " GROUP BY Data" + Chr(13)
                Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
                '************************************************************************************************************************
                MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
                '************************************************************************************************************************
                SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpCod)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Cnpj = TblCons("Cnpj")
                Set TblCons = Nothing
                '************************************************************************************************************************
                SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Fornecedor = TblCons("Codigo")
                Set TblCons = Nothing
                '********************************************************************************************************************
                TipoMovimento = "001"
                '********************************************************************************************************************
                Cfop = "5929"
                '********************************************************************************************************************
                If Not (TblConsEcf.EOF) Then
                    TblConsEcf.MoveFirst
                    While Not (TblConsEcf.EOF)
                        '************************************************************************************************************
                        '**************************** AJUSTANDO DIFERENÇA DE PRODUTOS ***********************************************
                        '************************************************************************************************************
                        SQL = "SELECT Registro FROM VendaEcf" + Chr(13)
                        SQL = SQL + " WHERE Data = " + MsqlDat(TblConsEcf("Data")) + Chr(13)
                        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsReg.EOF) Then
                            TblConsReg.MoveFirst
                            While Not (TblConsReg.EOF)
                               '*****************************************************************************************************
                                SQL = " SELECT SUM(Total) AS ValorTotal FROM VendaEcfItem" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                TotalEcf = TblConsTot("ValorTotal")
                                Set TblConsTot = Nothing
                                '****************************************************************************************************
                                SQL = "SELECT SUM(Total) AS Total FROM VendaEcfProd" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                TotalEcfProd = TblConsTot("Total")
                                Set TblConsTot = Nothing
                                '****************************************************************************************************
                                If TotalEcfProd <> TotalEcf And TotalEcf <> 0 Then
                                    Perc = TotalEcfProd / TotalEcf
                                    '************************************************************************************************
                                    SQL = " UPDATE VendaEcfProd SET " + Chr(13)
                                    SQL = SQL + " Total = ROUND(Total / " + MSqlNum(Perc) + ",2)," + Chr(13)
                                    SQL = SQL + " Unitario = ROUND(Total / " + MSqlNum(Perc) + ",2) / Quantidade" + Chr(13)
                                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                    AbreTabela.SqlSELECT (SQL)
                                    '************************************************************************************************
                                    SQL = " SELECT SUM(Total) AS Total FROM VendaEcfProd" + Chr(13)
                                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                    TotalEcfProd = TblConsTot("Total")
                                    Set TblConsTot = Nothing
                                    '************************************************************************************************
                                    If TotalEcfProd <> TotalEcf Then
                                        Dif = TotalEcfProd - TotalEcf
                                        '********************************************************************************************
                                        SQL = " SELECT Produto FROM (" + Chr(13)
                                        SQL = SQL + "                      SELECT Produto FROM VendaEcfProd" + Chr(13)
                                        SQL = SQL + "                      WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                        SQL = SQL + "                      ORDER BY Total DESC" + Chr(13)
                                        SQL = SQL + "                      )"
                                        SQL = SQL + " WHERE ROWNUM = 1"
                                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                        ProdMax = TblConsTot("Produto")
                                        Set TblConsTot = Nothing
                                        '********************************************************************************************
                                        SQL = " UPDATE VendaEcfProd SET " + Chr(13)
                                        SQL = SQL + " Total = Total - " + MSqlNum(Dif) + "," + Chr(13)
                                        SQL = SQL + " Unitario = (Total - " + MSqlNum(Dif) + ") / Quantidade" + Chr(13)
                                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsReg("Registro")) + Chr(13)
                                        SQL = SQL + " AND   Produto = " + MSqlStr(ProdMax) + Chr(13)
                                        AbreTabela.SqlSELECT (SQL)
                                    End If
                                End If
                                TblConsReg.MoveNext
                            Wend
                        End If
                        Set TblConsReg = Nothing
                        '************************************************************************************************************
            '****************************************************************************************************************************
'            If LogLivro = False Then
'                If RegistroPadrao = True Then
'                   SQL = " SELECT Registro " + Chr(13)
'                   SQL = SQL + " FROM ( " + Chr(13)
'                   SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                   SQL = SQL + "  MINUS" + Chr(13)
'                   SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                   SQL = SQL + "  )" + Chr(13)
'                   SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                   Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                   Registro = TblEstGems("Registro")
'                   Set TblEstGems = Nothing
'                Else
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                End If
'            Else
                SQL = " SELECT Linner.EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
'            End If
               '************************************************************************************************************************
                Registro = PFormat(Registro, "########")
                '************************************************************************************************************************
                         '************************************************************************************************************
                        RegistroFin = PFormat(Registro, "########")
                        '************************************************************************************************************
                        MascTip = "##/##/####": MascCpo = TblConsEcf("Data"): Mascara: DataSql = MascRetSql
                        '************************************************************************************************************
                        GoSub GeraGems
                        '************************************************************************************************************
                        Call SqlLdrCtl(CaminhoOracle, "EstGemsItem", PastaLinner + "ControlGemsItem.Txt", 1, False)
                        '************************************************************************************************************
                        SQL = " SELECT Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total" + Chr(13)
                        SQL = SQL + " FROM (" + Chr(13)
                        '------------------------------------------------------------------------------------------------------------
                        SQL = SQL + "       SELECT Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total FROM VendaEcfProd" + Chr(13)
                        SQL = SQL + "       WHERE Registro" + Chr(13)
                        SQL = SQL + "       IN (SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + "           WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                        SQL = SQL + "           AND   GemsOk IS NULL " + Chr(13)
                        SQL = SQL + "           AND   ConferidoOk IS NOT NULL " + Chr(13)
                        SQL = SQL + "           AND   CanceladoOk IS NULL " + Chr(13)
                        SQL = SQL + "           AND   Data = " + DataSql + Chr(13)
                        SQL = SQL + "          )" + Chr(13)
                        SQL = SQL + "       AND   (Registro,Produto) NOT IN (SELECT Registro,Produto FROM VendaEcfSubItem)" + Chr(13)
                        SQL = SQL + "       GROUP BY Produto" + Chr(13)
                        '------------------------------------------------------------------------------------------------------------
                        SQL = SQL + "       UNION ALL" + Chr(13)
                        '------------------------------------------------------------------------------------------------------------
                        SQL = SQL + "       SELECT SubItem AS Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total FROM VendaEcfSubItem" + Chr(13)
                        SQL = SQL + "       WHERE Registro" + Chr(13)
                        SQL = SQL + "       IN (SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + "           WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                        SQL = SQL + "           AND   GemsOk IS NULL " + Chr(13)
                        SQL = SQL + "           AND   ConferidoOk IS NOT NULL " + Chr(13)
                        SQL = SQL + "           AND   CanceladoOk IS NULL " + Chr(13)
                        SQL = SQL + "           AND   Data = " + DataSql + Chr(13)
                        SQL = SQL + "          )" + Chr(13)
                        SQL = SQL + "       GROUP BY SubItem" + Chr(13)
                        '------------------------------------------------------------------------------------------------------------
                        SQL = SQL + "      )" + Chr(13)
                        '------------------------------------------------------------------------------------------------------------
                        SQL = SQL + " GROUP BY Produto" + Chr(13)
                        Set TblConsEcfItem = AbreTabela.SqlSELECT(SQL)
                        '************************************************************************************************************
                        Termometro.Visible = True
                        Termometro.Min = 0
                        Termometro.Value = 0
                        Termometro.Max = PSqlCount(SQL)
                        Set TblCons = Nothing
                        '************************************************************************************************************
                        If Not (TblConsEcfItem.EOF) Then
                            TblConsEcfItem.MoveFirst
                            While Not (TblConsEcfItem.EOF)
                                Produto = TblConsEcfItem("Produto")
                                Quantidade = TblConsEcfItem("Quantidade")
                                Total = TblConsEcfItem("Total")
                                If Quantidade <> 0 Then
                                    Unitario = Total / Quantidade
                                Else
                                    Unitario = 0
                                End If
                                DataBase = Format(TblConsEcf("Data"), "DD/MM/YY")
                                '****************************************************************************************************
                                CustoFinal = VerificarCusto("CustoTransferencia", Produto, EmpCod, DataBase)
                                '****************************************************************************************************
                                Decreto = "0000" 'Vinculo_ProdutoDecreto(Produto, DataBase, "Saida")
                                '****************************************************************************************************
                                GoSub GeraGemsItem
                                '****************************************************************************************************
                                Me.Caption = "Exportando Gems de Ecfs : " + Registro + "  -   " + CStr(Format(TblConsEcf("Data"), "DD/MM/YY")) + "  -   " + Produto
                                '****************************************************************************************************
                                TblConsEcfItem.MoveNext
                                '****************************************************************************************************
                                If Termometro.Value < Termometro.Max Then Termometro.Value = Termometro.Value + 1
                                '****************************************************************************************************
                                DoEvents
                            Wend
                        End If
                        Set TblConsEcfItem = Nothing
                        '************************************************************************************************************
                        LblMsn = "EXPORTANDO PRODUTOS"
                        '************************************************************************************************************
                        Close #1
                        '************************************************************************************************************
                        Call SqlLdrExe(PastaLinner + "ControlGemsItem.Txt")
                        '************************************************************************************************************
                        TblConsEcf.MoveNext
                    Wend
                End If
                Set TblConsEcf = Nothing
                '********************************************************************************************************************
                Termometro.Visible = False
                '********************************************************************************************************************
                LblMsn = "MARCANDO ECF PARA NÃO CARREGAR NOVAMENTE"
                '********************************************************************************************************************
                SQL = "UPDATE VendaEcf SET" + Chr(13)
                SQL = SQL + " GemsOk = " + MSqlStr("X") + "," + Chr(13)
                SQL = SQL + " EstoqueOk = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                SQL = SQL + " AND   GemsOk IS NULL " + Chr(13)
                SQL = SQL + " AND   ConferidoOk IS NOT NULL " + Chr(13)
                SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfProd)" + Chr(13)
                SQL = SQL + " AND   Data = " + MsqlDat(Dats) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
            End If
            '****************************************************************************************************************************
            '****************************************************************************************************************************
            '****************************************************************************************************************************
            '****************************************************************************************************************************
            If ChkTipo(1).Value = 1 Then
                '************************************************************************************************************************
                Screen.MousePointer = vbHourglass
                '************************************************************************************************************************
            '****************************************************************************************************************************
'            If LogLivro = False Then
'                If RegistroPadrao = True Then
'                   SQL = " SELECT Registro " + Chr(13)
'                   SQL = SQL + " FROM ( " + Chr(13)
'                   SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                   SQL = SQL + "  MINUS" + Chr(13)
'                   SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                   SQL = SQL + "  )" + Chr(13)
'                   SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                   Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                   Registro = TblEstGems("Registro")
'                   Set TblEstGems = Nothing
'                Else
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                End If
'            Else
                SQL = " SELECT Linner.EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
'            End If
                 '************************************************************************************************************************
                Registro = PFormat(Registro, "########")
                '************************************************************************************************************************
              '************************************************************************************************************************
                SQL = "SELECT Data FROM VendaEcf" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                SQL = SQL + " AND   GerencialOk IS NULL " + Chr(13)
                SQL = SQL + " AND   GemsGerencialOk IS NULL " + Chr(13)
                SQL = SQL + " AND   ConferidoOk IS NOT NULL " + Chr(13)
                SQL = SQL + " AND   CanceladoOk IS NULL " + Chr(13)
                SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfProd)" + Chr(13)
                SQL = SQL + " AND   Data  = " + MsqlDat(Dats) + Chr(13)
                SQL = SQL + " GROUP BY Data"
                Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
                '************************************************************************************************************************
                MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
                '************************************************************************************************************************
                SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpCod)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Cnpj = TblCons("Cnpj")
                Set TblCons = Nothing
                '************************************************************************************************************************
                SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Fornecedor = TblCons("Codigo")
                Set TblCons = Nothing
                '********************************************************************************************************************
                TipoMovimento = "001"
                '********************************************************************************************************************
                Cfop = "5929"
                '********************************************************************************************************************
                If Not (TblConsEcf.EOF) Then
                    TblConsEcf.MoveFirst
                    While Not (TblConsEcf.EOF)
                        '************************************************************************************************************
                        MascTip = "########": MascCpo = Registro + 1: Mascara: Registro = MascRet
                        '************************************************************************************************************
                        RegistroFin = PFormat(Registro, "########")
                        '************************************************************************************************************
                        MascTip = "##/##/####": MascCpo = TblConsEcf("Data"): Mascara: DataSql = MascRetSql
                        '************************************************************************************************************
                        GoSub GeraGems
                        '************************************************************************************************************
                        Call SqlLdrCtl(CaminhoOracle, "EstGemsItem", PastaLinner + "ControlGemsItem.Txt", 1, False)
                        '************************************************************************************************************
                        SQL = " SELECT Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total FROM" + Chr(13)
                        SQL = SQL + "(SELECT Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total FROM VendaEcfProd" + Chr(13)
                        SQL = SQL + " WHERE Registro IN(SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + " IN  (SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + "      WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                        SQL = SQL + "      AND   GerencialOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   GemsGerencialOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   ConferidoOk IS NOT NULL " + Chr(13)
                        SQL = SQL + "      AND   CanceladoOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   Data = " + DataSql + Chr(13)
                        SQL = SQL + "     )" + Chr(13)
                        SQL = SQL + " AND   (Registro,Produto) NOT IN (SELECT Registro,Produto FROM VendaEcfSubItem)" + Chr(13)
                        SQL = SQL + " GROUP BY Produto" + Chr(13)
                        SQL = SQL + " UNION ALL" + Chr(13)
                        SQL = SQL + " SELECT SubItem AS Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total FROM VendaEcfSubItem" + Chr(13)
                        SQL = SQL + " WHERE Registro IN(SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + " IN  (SELECT Registro  FROM VendaEcf" + Chr(13)
                        SQL = SQL + "      WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                        SQL = SQL + "      AND   GerencialOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   GemsGerencialOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   ConferidoOk IS NOT NULL " + Chr(13)
                        SQL = SQL + "      AND   CanceladoOk IS NULL " + Chr(13)
                        SQL = SQL + "      AND   Data = " + DataSql + Chr(13)
                        SQL = SQL + "     )" + Chr(13)
                        SQL = SQL + " GROUP BY SubItem" + Chr(13)
                        SQL = SQL + ")" + Chr(13)
                        SQL = SQL + " GROUP BY Produto" + Chr(13)
                        Set TblConsEcfItem = AbreTabela.SqlSELECT(SQL)
                        '************************************************************************************************************
                        Termometro.Visible = True
                        Termometro.Min = 0
                        Termometro.Max = PSqlCount(SQL)
                        Termometro.Value = 0
                        Set TblCons = Nothing
                        '************************************************************************************************************
                        If Not (TblConsEcfItem.EOF) Then
                            TblConsEcfItem.MoveFirst
                            While Not (TblConsEcfItem.EOF)
                                Produto = TblConsEcfItem("Produto")
                                Quantidade = TblConsEcfItem("Quantidade")
                                Total = TblConsEcfItem("Total")
                                If Quantidade <> 0 Then
                                    Unitario = Total / Quantidade
                                Else
                                    Unitario = 0
                                End If
                                DataBase = Format(TblConsEcf("Data"), "DD/MM/YY")
                                '****************************************************************************************************
                                CustoFinal = VerificarCusto("CustoTransferencia", Produto, EmpCod, DataBase)
                                '****************************************************************************************************
                                GoSub GeraGemsItem
                                '****************************************************************************************************
                                Me.Caption = Registro + "  -   " + CStr(Format(TblConsEcf("Data"), "DD/MM/YY")) + "  -   " + Produto
                                '****************************************************************************************************
                                TblConsEcfItem.MoveNext
                                '****************************************************************************************************
                                If Termometro.Value < Termometro.Max Then Termometro.Value = Termometro.Value + 1
                                '****************************************************************************************************
                                DoEvents
                            Wend
                        End If
                        Set TblConsEcfItem = Nothing
                        '************************************************************************************************************
                        LblMsn = "EXPORTANDO PRODUTOS"
                        '************************************************************************************************************
                        Close #1
                        '************************************************************************************************************
                        Call SqlLdrExe(PastaLinner + "ControlGemsItem.Txt")
                        '************************************************************************************************************
                        TblConsEcf.MoveNext
                    Wend
                End If
                Set TblConsEcf = Nothing
                '********************************************************************************************************************
                Termometro.Visible = False
                '********************************************************************************************************************
                LblMsn = "MARCANDO ECF PARA NÃO CARREGAR NOVAMENTE"
                '********************************************************************************************************************
                SQL = "UPDATE VendaEcf SET" + Chr(13)
                SQL = SQL + " GemsGerencialOk = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                SQL = SQL + " AND   GerencialOk IS NULL " + Chr(13)
                SQL = SQL + " AND   GemsGerencialOk IS NULL " + Chr(13)
                SQL = SQL + " AND   ConferidoOk IS NOT NULL " + Chr(13)
                SQL = SQL + " AND   Registro IN (SELECT Registro FROM VendaEcfProd)" + Chr(13)
                SQL = SQL + " AND   Data <= " + MsqlDat(Dats) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
            End If
            '************************************************************************************************************************
            '************************************************************************************************************************
            '************************************************************************************************************************
        End If
    Next Empr
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
    Me.Caption = Titulo
    Unload Me
    Exit Sub
GeraGems:
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
            '****************************************************************************************************************************
'            If LogLivro = False Then
'                If RegistroPadrao = True Then
'                   SQL = " SELECT Registro " + Chr(13)
'                   SQL = SQL + " FROM ( " + Chr(13)
'                   SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                   SQL = SQL + "  MINUS" + Chr(13)
'                   SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                   SQL = SQL + "  )" + Chr(13)
'                   SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                   Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                   Registro = TblEstGems("Registro")
'                   Set TblEstGems = Nothing
'                Else
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                End If
'            Else
                SQL = " SELECT Linner.EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
'            End If
            Registro = PFormat(Registro, "########")
              '************************************************************************************************************************
                Registro = PFormat(Registro, "########")
                '************************************************************************************************************************
         SQL = " INSERT INTO EstGems (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " TipoGems," + Chr(13)
        SQL = SQL + " EmpresaEntrada," + Chr(13)
        SQL = SQL + " EmpresaSaida," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Prazo," + Chr(13)
        SQL = SQL + " DocumentoEmitente," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " DocumentoEspecie," + Chr(13)
        SQL = SQL + " DocumentoSerie," + Chr(13)
        SQL = SQL + " DocumentoData," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " CFOP," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIpi," + Chr(13)
        SQL = SQL + " BaseIcms," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " ValorTotal," + Chr(13)
        SQL = SQL + " Aplicacao," + Chr(13)
        SQL = SQL + " DescontoItem," + Chr(13)
        SQL = SQL + " FreteItem," + Chr(13)
        SQL = SQL + " FreteAliquota," + Chr(13)
        SQL = SQL + " DespAces," + Chr(13)
        SQL = SQL + " DespAcesItem," + Chr(13)
        SQL = SQL + " DespAcesAliquota," + Chr(13)
        SQL = SQL + " Observacao," + Chr(13)
        SQL = SQL + " PagarCalcular," + Chr(13)
        SQL = SQL + " FiscaisCalcular," + Chr(13)
        SQL = SQL + " ContabilCalcular," + Chr(13)
        SQL = SQL + " ConferidoOk," + Chr(13)
        SQL = SQL + " EtiquetaOk," + Chr(13)
        SQL = SQL + " UsuarioCadastro)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(PFormat(Registro, "########")) + "," + Chr(13)                                                                   'REGISTRO
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                                                      'EMPRESA
        If ChkTipo(0).Value = 1 Then
            SQL = SQL + MSqlStr("7") + "," + Chr(13)                                                                     'TIPOGEMS
        Else
            SQL = SQL + MSqlStr("8") + "," + Chr(13)                                                                     'TIPOGEMS
        End If
        SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'EMPRESAENTRADA
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                                                      'EMPRESA SAIDA
        SQL = SQL + MsqlDat(TblConsEcf("Data")) + "," + Chr(13)                                                          'DATA
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'PRAZO
        SQL = SQL + MSqlStr(Fornecedor) + "," + Chr(13)                                                                  'DOCUMENTOEMITENTE
        SQL = SQL + AspTip + Format(TblConsEcf("Data"), "DDMMYY") + AspTip + "," + Chr(13)                               'DOCUMENTO
        SQL = SQL + AspTip + "MR" + AspTip + "," + Chr(13)                                                               'DOCUMENTOESPECIE
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DOCUMENTOSERIE
        MascTip = "##/##/####": MascCpo = TblConsEcf("Data"): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)                                                                           'DOCUMENTODATA
        SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)                                                               'TIPOMOVIMENTO
        SQL = SQL + MSqlStr(Cfop) + "," + Chr(13)                                                                        'CFOP
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'IPI
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'ICMS
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'ICMSST
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'SEGFRETE
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'DESCONTO
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'BASEIPI
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'BASEICMS
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'VALORCONTABIL
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'VALORTOTAL
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'APLICACAO
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DESCONTOITEM
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'FRETEITEM
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'FRETEALIQUOTA
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'DESPACES
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DESPACESITEM
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'DESPACESALIQUOTA
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'OBSERVACAO
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'PAGARCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'FISCAISCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'CONTABILCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'CONFERIDOOK
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'ETIQUETAOK
        SQL = SQL + MSqlStr(UsuarioOracle) + ")" + Chr(13)                                                               'USUARIOCADASTRO
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraGemsItem:
        '************************************************************************************************************************
        '***************************************** ESTGEMSITEM ******************************************************************
        '************************************************************************************************************************
        SqlLdrBuf = 1
        For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = PFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Ipi") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("SegFrete") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIpi") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Reducao") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Custo") Then SqlLdrCpo = MFormat(CustoFinal, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Etiqueta") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Estoque") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DespAces") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Embalagem") Then SqlLdrCpo = "1": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Sequencia") Then SqlLdrCpo = "000000": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontoRat") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontOper") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("PisBase") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Pis") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CofinsBase") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cofins") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Decreto") Then SqlLdrCpo = Decreto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If IntegracaoTerceiros = True Then
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            End If
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cfop") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cst") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorIcms") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CstPis") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CstCofins") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CstIpi") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("AliquotaPis") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("AliquotaCofins") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorSTNaoDestacado") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsStRec") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsStRec") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CatIcmsSt") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsDest") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsRemet") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Fecp") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsDeson") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DespAcesNt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("FecpSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Fem") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("FemBase") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("FemAliquota") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
        Next SqlLdrCol
        '************************************************************************************************************************
        Return
End Sub
Private Sub CmdTeste_Click()
        FraEcf.Visible = False
        CmdImpOk.Enabled = False
        CmdExcluir.Enabled = False
        CmdTeste.Enabled = False
        CmdImpOk.Enabled = False
        DoEvents
        Me.Hide
        Dias = UCase(InputBox("QUANTIDADE DE DIAS A ANALISAR", "ATENÇÃO ! ! !", "7", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        Me.Show: DoEvents
        If MVal(Dias) = 0 Then Exit Sub
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + "                 SELECT" + Chr(13)
        SQL = SQL + "                 Gems," + Chr(13)
        SQL = SQL + "                 Data," + Chr(13)
        SQL = SQL + "                 Produto," + Chr(13)
        SQL = SQL + "                 SUM(QtdGems) AS QtdGems," + Chr(13)
        SQL = SQL + "                 SUM(Qtdmov) AS Qtdmov" + Chr(13)
        SQL = SQL + "                 FROM(" + Chr(13)
        SQL = SQL + "                       SELECT" + Chr(13)
        SQL = SQL + "                       G.Registro AS Gems," + Chr(13)
        SQL = SQL + "                       G.Data AS Data," + Chr(13)
        SQL = SQL + "                       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "                       I.Quantidade AS QtdGems," + Chr(13)
        SQL = SQL + "                       0 AS Qtdmov" + Chr(13)
        SQL = SQL + "                       FROM EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "                       WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                       AND   G.Data >= " + MsqlDat(CDate(TblWorkEmp("Data")) - Dias) + Chr(13)
        SQL = SQL + "                       AND   G.TipoGems = '7'" + Chr(13)
        SQL = SQL + "                       AND   G.ConferidoOk IS NOT NULL" + Chr(13)
        SQL = SQL + "                       UNION ALL" + Chr(13)
        SQL = SQL + "                       SELECT" + Chr(13)
        SQL = SQL + "                       Gems AS Gems," + Chr(13)
        SQL = SQL + "                       Data AS Data," + Chr(13)
        SQL = SQL + "                       Produto AS Produto," + Chr(13)
        SQL = SQL + "                       0 AS QtdGems," + Chr(13)
        SQL = SQL + "                       Quantidade" + Chr(13)
        SQL = SQL + "                       FROM LivEstMovimento" + Chr(13)
        SQL = SQL + "                       WHERE Tipo = 'SAIDA.FAT'" + Chr(13)
        SQL = SQL + "                       AND   Data >= " + MsqlDat(CDate(TblWorkEmp("Data")) - Dias) + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + "                 GROUP BY" + Chr(13)
        SQL = SQL + "                 Gems," + Chr(13)
        SQL = SQL + "                 Data," + Chr(13)
        SQL = SQL + "                 Produto" + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + " WHERE   QtdGems <> Qtdmov" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + " Gems," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Produto"
        Me.Show: DoEvents
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Open PastaLinner + "VIDEO" For Output As #1
        Print #1, "REGISTRO    DATA    PRODUTO        GEMS           MOV. "
        Print #1, "-------------------------------------------------------"
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, TblCons("Gems") + " ";
                Print #1, Format(TblCons("Data"), "DD/MM/YYYY") + " ";
                Print #1, TblCons("Produto") + " ";
                Print #1, MFormat(TblCons("QtdGems"), "99999999#.###") + " ";
                Print #1, MFormat(TblCons("QtdMov"), "99999999#.###")
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
      Close
      Screen.MousePointer = 0
      Arq = PastaLinner + "Video": Set Chamada = CreateObject("Wscript.Shell"): Chamada.Run "Notepad.Exe " + Arq, 3, 1: Set Chamada = Nothing
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
