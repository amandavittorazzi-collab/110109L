VERSION 5.00
Begin VB.Form FrmLivOperRxSuperusExcluir 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exclusão de Lançamentos Fiscais-Superus"
   ClientHeight    =   6450
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11475
   Icon            =   "FrmLivOperRxSuperusExcluir.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6450
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin VB.ListBox ListaEmpresa 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2490
         Left            =   750
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   1050
         Width           =   4545
      End
      Begin VB.TextBox TxtDataFin 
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
         Left            =   9060
         MaxLength       =   10
         TabIndex        =   8
         Top             =   3360
         Width           =   1150
      End
      Begin VB.TextBox TxtDataIni 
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
         Left            =   7710
         MaxLength       =   10
         TabIndex        =   7
         Top             =   3360
         Width           =   1150
      End
      Begin VB.Frame Frame2 
         Height          =   1185
         Left            =   6510
         TabIndex        =   3
         Top             =   1470
         Width           =   4455
         Begin VB.CheckBox ChkTipo 
            Caption         =   "01 - Compras e Entradas Diversas  (GEMS)  "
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
            Index           =   1
            Left            =   240
            TabIndex        =   6
            Top             =   300
            Width           =   3915
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "02 - Vendas e Faturamento   (PEDIDOS)"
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
            Index           =   2
            Left            =   240
            TabIndex        =   5
            Top             =   510
            Width           =   3915
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "03 - Vendas e Faturamento   (ECFs) "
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
            Index           =   3
            Left            =   240
            TabIndex        =   4
            Top             =   720
            Width           =   3915
         End
      End
      Begin VB.CommandButton CmdExcluir 
         Appearance      =   0  'Flat
         Caption         =   "&Excluir"
         Height          =   1050
         Left            =   150
         Picture         =   "FrmLivOperRxSuperusExcluir.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5040
         Width           =   5550
      End
      Begin VB.CommandButton CmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "&Sair"
         Height          =   1050
         Left            =   5640
         Picture         =   "FrmLivOperRxSuperusExcluir.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5040
         Width           =   5600
      End
      Begin VB.Label LblObs 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Index           =   1
         Left            =   270
         TabIndex        =   14
         Top             =   4380
         Visible         =   0   'False
         Width           =   10725
      End
      Begin VB.Label LblObs 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   555
         Index           =   0
         Left            =   270
         TabIndex        =   13
         Top             =   3870
         Visible         =   0   'False
         Width           =   10725
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   750
         TabIndex        =   11
         Top             =   750
         Width           =   4515
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "à"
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
         Left            =   8910
         TabIndex        =   10
         Top             =   3420
         Width           =   90
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Data :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6960
         TabIndex        =   9
         Top             =   3420
         Width           =   465
      End
   End
End
Attribute VB_Name = "FrmLivOperRxSuperusExcluir"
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
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    DataIni = MDataPri(TblWorkEmp("Data"))
    DataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
End Sub
Private Sub CmdExcluir_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox "Selecione pelo menos uma empresa", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    For A = 1 To 3
        If ChkTipo(A).Value = 1 Then ChkTipoOk = True
    Next A
    If ChkTipoOk = False Then
        MsgBox "Selecione pelo menos um tipo", vbExclamation, "Atenção !!!"
        ChkTipo(1).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdExcluir.Enabled = False
    CmdCancel.Enabled = False
    ChkTipoOk = False
    '****************************************************************************************************************************
    For A = 0 To 1
        LblObs(A).Visible = True
    Next A
    If ChkTipo(1).Value = 1 Then
       For Emp = 0 To ListaEmpresa.ListCount - 1
           If ListaEmpresa.Selected(Emp) = True Then
                Empresa = Left(ListaEmpresa.List(Emp), 2)
                LblObs(1).Caption = ChkTipo(1).Caption: DoEvents
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("LivEstMovimento") Then
                    LblObs(0).Caption = "Excluindo LivEstMovimento " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE LivEstMovimento" + Chr(13)
                    SQL = SQL + " WHERE Gems IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsAplicacao") Then
                    LblObs(0).Caption = "Excluindo EstGemsAplicacao " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsAplicacao" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsDesc") Then
                    LblObs(0).Caption = "Excluindo EstGemsDesc " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsDesc" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsFiscais") Then
                    LblObs(0).Caption = "Excluindo EstGemsFiscais " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsItem") Then
                    LblObs(0).Caption = "Excluindo EstGemsItem " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsItem" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsPagar") Then
                    LblObs(0).Caption = "Excluindo EstGemsPagar " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsPagar" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsCaf") Then
                    LblObs(0).Caption = "Excluindo EstGemsCaf " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsCaf" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstgemsSpedObs") Then
                    LblObs(0).Caption = "Excluindo EstgemsSpedObs " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstgemsSpedObs" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGemsServ") Then
                    LblObs(0).Caption = "Excluindo EstGemsServ " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGemsServ" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("EstGems") Then
                    LblObs(0).Caption = "Excluindo EstGems " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE EstGems" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM EstGems" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
           End If
       Next Emp
    End If
    If ChkTipo(2).Value = 1 Then
       For Emp = 0 To ListaEmpresa.ListCount - 1
           If ListaEmpresa.Selected(Emp) = True Then
                Empresa = Left(ListaEmpresa.List(Emp), 2)
                LblObs(1).Caption = ChkTipo(2).Caption: DoEvents
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoServ") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoServ " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoServ" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoParcela") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoParcela " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoParcela" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoItem") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoItem " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoItem" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoFiscais") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoFiscais " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoExport") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoExport " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoExport" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoComissao") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoComissao " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoComissao" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedidoSpedObs") Then
                    LblObs(0).Caption = "Excluindo VendaPedidoSpedObs " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedidoSpedObs" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaPedido") Then
                    LblObs(0).Caption = "Excluindo VendaPedido " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaPedido" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaPedido" + Chr(13)
                    SQL = SQL + "                     WHERE DataPedido BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '************************************************************************************************************************
                If TabelaExiste("NotaInutilizada") Then
                    LblObs(0).Caption = "Excluindo Notas Inutilizadas " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE NotaInutilizada " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
           End If
       Next Emp
    End If
    If ChkTipo(3).Value = 1 Then
       For Emp = 0 To ListaEmpresa.ListCount - 1
           If ListaEmpresa.Selected(Emp) = True Then
                Empresa = Left(ListaEmpresa.List(Emp), 2)
                LblObs(1).Caption = ChkTipo(3).Caption: DoEvents
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfProd") Then
                    LblObs(0).Caption = "Excluindo VendaEcfProd " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfProd" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfItem") Then
                    LblObs(0).Caption = "Excluindo VendaEcfItem " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfItem" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfFiscais") Then
                    LblObs(0).Caption = "Excluindo VendaEcfFiscais " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfCupomItem") Then
                    LblObs(0).Caption = "Excluindo VendaEcfCupomItem " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfCupomItem" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfCupom") Then
                    LblObs(0).Caption = "Excluindo VendaEcfCupom " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfCupom" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
                If TabelaExiste("VendaEcfCupomNfce") Then
                    LblObs(0).Caption = "Excluindo VendaEcfCupom " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcfCupomNfce" + Chr(13)
                    SQL = SQL + " WHERE Registro IN (" + Chr(13)
                    SQL = SQL + "                     SELECT Registro FROM VendaEcf" + Chr(13)
                    SQL = SQL + "                     WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + "                     AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + "                     AND   BloqueioFinal IS NULL" + Chr(13)
                    SQL = SQL + "                    )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                 '******************************************************************************************************************
                If TabelaExiste("VendaEcf") Then
                    LblObs(0).Caption = "Excluindo VendaEcf " + ListaEmpresa.List(Emp): DoEvents
                    SQL = " DELETE VendaEcf" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
                    SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '******************************************************************************************************************
                '******************************************************************************************************************
           End If
       Next Emp
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    FrmLivOperRxSuperus.Show
    Unload Me
End Sub
    '****************************************************************************************************************************
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        If Format(TxtDataIni, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataIni = DataIni: TxtDataIni.SetFocus
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Format(TxtDataFin, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataFin = DataFin: TxtDataFin.SetFocus
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
           TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    If Index = 1 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("E") + Chr(13)
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If (Index = 2 And ChkTipo(Index).Value = 1) Or (Index = 3 And ChkTipo(Index).Value = 1) Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("S")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
End Sub
Private Sub ListaEmpresa_Click()
    Dim OpcaoImport As Integer
    Dim Mod1 As String
    OpcaoImport = 0
    Mod1 = ""
    If ChkTipo(1).Value = 1 Then
        Mod1 = "'E'"
        OpcaoImport = OpcaoImport + 1
    End If
    If (ChkTipo(2).Value = 1 Or ChkTipo(3).Value = 1) Then
        If OpcaoImport <> 0 Then Mod1 = Mod1 + ","
        Mod1 = Mod1 + "'S'"
        OpcaoImport = OpcaoImport + 1
    End If
    If Mod1 <> "" Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 If OpcaoImport <> 0 Then
                    SQL = SQL + " AND (Modulo IN (" + Mod1 + ")) " + Chr(13)
                 End If
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If TblCons(0) <> 0 Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa Marcada !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     Set TblCons = Nothing
                     ListaEmpresa.Selected(Emp) = False
                 End If
            End If
        Next Emp
    End If
'    For Emp = 0 To ListaEmpresa.ListCount - 1
'        If ListaEmpresa.Selected(Emp) = True Then
'             SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'             SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
'             SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
'             SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
'             SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
'             SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
'             Set TblCons = AbreTabela.SqlSELECT(SQL)
'             If TblCons(0) <> 0 Then
'                 Me.Hide
'                 MsgBox "Existe Fechamento para a Empresa Marcada !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
'                 Me.Show
'                 Set TblCons = Nothing
'                 ListaEmpresa.Selected(Emp) = False
'             End If
'        End If
'    Next Emp
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    FrmLivOperRxSuperus.Show
End Sub

