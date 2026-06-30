VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmCombVincGems 
   Caption         =   "Vincular Recebimento de Combustível a GEMS"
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
   Icon            =   "FrmCombVincGems.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      Begin VB.OptionButton OptSel 
         Caption         =   "Geral"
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
         Left            =   800
         TabIndex        =   18
         Top             =   1700
         Width           =   1700
      End
      Begin VB.OptionButton OptSel 
         Caption         =   "Não Vinculados"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   210
         Index           =   0
         Left            =   800
         TabIndex        =   16
         Top             =   1170
         Value           =   -1  'True
         Width           =   1700
      End
      Begin VB.OptionButton OptSel 
         Caption         =   "Vinculados"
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
         Height          =   210
         Index           =   1
         Left            =   800
         TabIndex        =   17
         Top             =   1440
         Width           =   1700
      End
      Begin VB.CommandButton CmdFiltro 
         Height          =   600
         Left            =   2760
         Picture         =   "FrmCombVincGems.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Filtrar"
         Top             =   480
         Width           =   600
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   600
         Left            =   10740
         Picture         =   "FrmCombVincGems.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Sair"
         Top             =   5700
         Width           =   600
      End
      Begin VB.CommandButton CmdOK 
         Height          =   600
         Left            =   10140
         Picture         =   "FrmCombVincGems.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Gravar"
         Top             =   5700
         Width           =   600
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8040
         MaxLength       =   19
         TabIndex        =   12
         Top             =   5900
         Width           =   1440
      End
      Begin VB.TextBox TxtTanque 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   855
         MaxLength       =   2
         TabIndex        =   9
         Top             =   5900
         Width           =   420
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3195
         Left            =   120
         TabIndex        =   7
         ToolTipText     =   "Duplo Click para Vincular"
         Top             =   2340
         Width           =   11235
      End
      Begin VB.TextBox TxtDataMin 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   90
         TabIndex        =   2
         Top             =   750
         Width           =   1100
      End
      Begin VB.TextBox TxtDataMax 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         TabIndex        =   4
         Top             =   750
         Width           =   1100
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   315
         Left            =   120
         Top             =   5520
         Visible         =   0   'False
         Width           =   9930
         _ExtentX        =   17515
         _ExtentY        =   556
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
         FillColor       =   14068992
         Picture         =   "FrmCombVincGems.frx":1D68
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.Image Image3 
         BorderStyle     =   1  'Fixed Single
         Height          =   930
         Left            =   7260
         Picture         =   "FrmCombVincGems.frx":1D84
         Stretch         =   -1  'True
         Top             =   900
         Width           =   945
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   840
         Left            =   6510
         Picture         =   "FrmCombVincGems.frx":5680
         Stretch         =   -1  'True
         Top             =   240
         Width           =   945
      End
      Begin VB.Label LblCapacidade 
         AutoSize        =   -1  'True
         Caption         =   "&Quant :"
         Height          =   210
         Left            =   7410
         TabIndex        =   11
         Top             =   5900
         Width           =   525
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Litros"
         Height          =   210
         Left            =   9540
         TabIndex        =   13
         Top             =   5900
         Width           =   405
      End
      Begin VB.Label LblTitulo 
         BackColor       =   &H00D6AD00&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "REGISTRO            DATA    DOCUMENTO    PRODUTO                            QTD.GEMS   TANQUE    QTD.TQ"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   120
         TabIndex        =   6
         Top             =   2070
         Width           =   11235
      End
      Begin VB.Label LblTanqueDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1320
         TabIndex        =   10
         Top             =   5900
         Width           =   5895
      End
      Begin VB.Label LblTanque 
         AutoSize        =   -1  'True
         Caption         =   "&Tanque :"
         Height          =   210
         Left            =   180
         TabIndex        =   8
         Top             =   5900
         Width           =   630
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00D6AD00&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PERÍODO"
         Height          =   270
         Left            =   90
         TabIndex        =   1
         Top             =   480
         Width           =   2505
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   1245
         TabIndex        =   3
         Top             =   780
         Width           =   120
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1860
         Left            =   9450
         Picture         =   "FrmCombVincGems.frx":5F4A
         Stretch         =   -1  'True
         Top             =   210
         Width           =   1845
      End
   End
End
Attribute VB_Name = "FrmCombVincGems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Me.Show: DoEvents
    AjustarRegFiscal
    CarregaDatas
End Sub
Private Sub AjustarRegFiscal()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " I.Produto," + Chr(13)
    SQL = SQL + " G.RegFiscal," + Chr(13)
    SQL = SQL + " G.Documento" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I," + Chr(13)
    SQL = SQL + "      CombVincGems C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = C.Produto" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   C.RegFiscal IS NULL"
    '*****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            SQL = " UPDATE CombVincGems SET" + Chr(13)
            SQL = SQL + " RegFiscal = " + MSqlStr(TblCons("RegFiscal")) + "," + Chr(13)
            SQL = SQL + " Documento = " + MSqlStr(TblCons("Documento")) + " " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
            SQL = SQL + " AND   Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
    End If
    '*****************************************************************************************************************************
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " I.Produto," + Chr(13)
    SQL = SQL + " G.RegFiscal," + Chr(13)
    SQL = SQL + " G.Documento" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I," + Chr(13)
    SQL = SQL + "      CombVincGems C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = C.Produto" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND   C.RegFiscal = G.RegFiscal" + Chr(13)
    SQL = SQL + " AND   C.Documento = G.Documento" + Chr(13)
    SQL = SQL + " AND   C.Registro <> G.Registro" + Chr(13)
    '*****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            SQL = " UPDATE CombVincGems SET" + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TblCons("Registro")) + "," + Chr(13)
            SQL = SQL + " WHERE RegFiscal = " + MSqlStr(TblCons("RegFiscal")) + Chr(13)
            SQL = SQL + " AND   Documento = " + MSqlStr(TblCons("Documento")) + Chr(13)
            SQL = SQL + " AND   Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            TblCons.MoveNext
            '*********************************************************************************************************************
        Wend
    End If
    '*****************************************************************************************************************************
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Termometro.Visible = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub


Private Sub CarregaDatas()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = "SELECT MIN(G.Data) AS Data" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDataMin = MNull(TblCons("Data"))
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT MAX(G.Data) AS Data" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDataMax = MNull(TblCons("Data"))
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    TxtDataMin.SetFocus
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    '*****************************************************************************************************************************
    If TxtDataMin = "" Then TxtDataMin.SetFocus: Exit Sub
    If TxtDataMax = "" Then TxtDataMax.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    CarregaLista
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptSel_Click(Index As Integer)
    '*****************************************************************************************************************************
    If TxtDataMin = "" Then TxtDataMin.SetFocus: Exit Sub
    If TxtDataMax = "" Then TxtDataMax.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    CarregaLista
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaLista()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Lista.Clear
    '*****************************************************************************************************************************
    TxtTanque = ""
    LblTanqueDescricao = ""
    TxtQuantidade = ""
    '*****************************************************************************************************************************
    LblTitulo = "REGISTRO            DATA    DOCUMENTO    PRODUTO                            QTD.GEMS   TANQUE    QTD.TQ"
    '*****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " G.Data," + Chr(13)
    SQL = SQL + " G.Documento||'-'||G.DocumentoEspecie AS Documento," + Chr(13)
    SQL = SQL + " I.Produto," + Chr(13)
    SQL = SQL + " P.Nome," + Chr(13)
    SQL = SQL + " ROUND(I.Quantidade * I.Embalagem,3) AS QuantidadeGems," + Chr(13)
    SQL = SQL + " C.Tanque," + Chr(13)
    SQL = SQL + " C.Quantidade" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I," + Chr(13)
    SQL = SQL + "      CadProduto P," + Chr(13)
    SQL = SQL + "      CombVincGems C " + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Registro = C.Registro (+)" + Chr(13)
    SQL = SQL + " AND   I.Produto = C.Produto (+)" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    If OptSel(0).Value = True Then
       SQL = SQL + " AND  ROUND(I.Quantidade * I.Embalagem) <> ROUND((SELECT NVL(SUM(NVL(Quantidade,0)),0) FROM CombVincGems WHERE Registro = G.Registro AND Produto = I.Produto))" + Chr(13)
    End If
    If OptSel(1).Value = True Then
       SQL = SQL + " AND  ROUND(I.Quantidade * I.Embalagem) = ROUND((SELECT NVL(SUM(NVL(Quantidade,0)),0) FROM CombVincGems WHERE Registro = G.Registro AND Produto = I.Produto))" + Chr(13)
    End If
    SQL = SQL + " ORDER BY G.Data,G.Registro,I.Produto,C.Tanque"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + TblCons("Registro") + " "
            Ms = Ms + Format(TblCons("Data"), "DD/MM/YYYY") + " "
            Ms = Ms + MLeftSt(TblCons("Documento"), 12) + " "
            Ms = Ms + TblCons("Produto") + " " + MLeftSt(TblCons("Nome"), 24) + " "
            Ms = Ms + PFormat(TblCons("QuantidadeGems"), "99999#.###") + "     "
            Ms = Ms + MLeftSt(TblCons("Tanque"), 3) + " "
            Ms = Ms + PFormat(TblCons("Quantidade"), "99999#.###") + " "
            Lista.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Lista_DblClick()
    TxtTanque.SetFocus
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin.Text)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin.Text: Mascara: TxtDataMin.Text = MascRet
        Lista.Clear
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax.Text)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax.Text: Mascara: TxtDataMax.Text = MascRet
        Lista.Clear
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtTanque_GotFocus()
     '************************************************************************************************************************
     If Lista.ListIndex < 0 Then
         MsgBox "Selecione uma GEMS", vbInformation, "Atenção !!!"
         Lista.SetFocus
         Exit Sub
     End If
    '************************************************************************************************************************
    MensStatusBar "[F1]-Grid"
    TxtTanque.SelStart = 0
    TxtTanque.SelLength = Len(TxtTanque)
    TxtTanque.BackColor = &H80000016
End Sub
Private Sub TxtTanque_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTanque = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtTanque
        FrmGridCombTanque.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTanque_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtTanque = "" Then
            TxtTanque.SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTanque_LostFocus()
    TxtTanque.BackColor = &H80000005
    MensStatusBar ""
    If FocoPoint = True Then Exit Sub
    If TxtTanque = "" Then Exit Sub
    TxtTanque = MFormat(TxtTanque, "##")
    SQL = "SELECT T.Nome,T.Combustivel,C.Nome AS NomeComb FROM CombTanque T,CombCombustivel C" + Chr(13)
    SQL = SQL + " WHERE T.Codigo = " + MSqlStr(TxtTanque) + Chr(13)
    SQL = SQL + " AND   T.Combustivel = C.Codigo" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCombTanque = AbreTabela.SqlSELECT(SQL)
    If Not (TblCombTanque.EOF) Then
        '************************************************************************************************************************
        LblTanqueDescricao = TblCombTanque("Nome") + "/" + TblCombTanque("Combustivel") + "-" + TblCombTanque("NomeComb")
        '************************************************************************************************************************
        Registro = Mid(Lista.List(Lista.ListIndex), 1, 8)
        Produto = Mid(Lista.List(Lista.ListIndex), 34, 7)
        '************************************************************************************************************************
        SQL = " SELECT Quantidade"
        SQL = SQL + " FROM CombVincGems" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " AND Produto = " + MSqlStr(Produto) + Chr(13)
        SQL = SQL + " AND Tanque = " + MSqlStr(TxtTanque) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtQuantidade = MFormat(TblCons("Quantidade"), "99999999#.###")
        Else
            TxtQuantidade = MFormat(0, "99999999#.###")
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
    Else
        MsgBox "Não Cadastrado", vbInformation, "Atenção"
        TxtTanque.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtQuantidade_GotFocus()
    TxtQuantidade.SelStart = 0
    TxtQuantidade.SelLength = Len(TxtQuantidade)
    TxtQuantidade.BackColor = &H80000016
End Sub
Private Sub TxtQuantidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQuantidade_LostFocus()
    TxtQuantidade.BackColor = &H80000005
    If Len(TxtQuantidade) <> 0 Then
        TxtQuantidade = MFormat(TxtQuantidade, "99999999#.###")
    End If
End Sub
Private Sub CmdOk_Click()
        '************************************************************************************************************************
        If Lista.ListIndex < 0 Then
            MsgBox "Selecione uma GEMS", vbInformation, "Atenção !!!"
            Lista.SetFocus
            Exit Sub
        End If
       '************************************************************************************************************************
        Registro = Mid(Lista.List(Lista.ListIndex), 1, 16)
        Produto = Mid(Lista.List(Lista.ListIndex), 42, 7)
        '************************************************************************************************************************
        SQL = " DELETE CombVincGems" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " AND Produto = " + MSqlStr(Produto) + Chr(13)
        SQL = SQL + " AND Tanque = " + MSqlStr(TxtTanque) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If MVal(TxtQuantidade) <> 0 Then
            SQL = " INSERT INTO CombVincGems (" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Produto," + Chr(13)
            SQL = SQL + " Tanque," + Chr(13)
            SQL = SQL + " Quantidade)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
            SQL = SQL + MSqlStr(TxtTanque) + "," + Chr(13)
            SQL = SQL + MSqlNum(TxtQuantidade) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        CarregaLista
        '************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    AjustarRegFiscal
    '*****************************************************************************************************************************
    ServerOk = ""
    Transfer = ""
End Sub
