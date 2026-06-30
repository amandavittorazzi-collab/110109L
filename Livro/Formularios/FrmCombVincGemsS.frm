VERSION 5.00
Begin VB.Form FrmCombVincGemsS 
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
   Icon            =   "FrmCombVincGemsS.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   15735
   ScaleWidth      =   28680
   StartUpPosition =   3  'Windows Default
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
         Value           =   -1  'True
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
         Height          =   210
         Index           =   1
         Left            =   800
         TabIndex        =   17
         Top             =   1430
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
         Height          =   210
         Index           =   0
         Left            =   800
         TabIndex        =   16
         Top             =   1170
         Width           =   1700
      End
      Begin VB.CommandButton CmdFiltro 
         Height          =   600
         Left            =   2760
         Picture         =   "FrmCombVincGemsS.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Filtrar"
         Top             =   480
         Width           =   600
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   600
         Left            =   10740
         Picture         =   "FrmCombVincGemsS.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Sair"
         Top             =   5700
         Width           =   600
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   600
         Left            =   10140
         Picture         =   "FrmCombVincGemsS.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Gravar"
         Top             =   5700
         Width           =   600
      End
      Begin VB.TextBox TxtCapacidade 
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
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   840
         Left            =   6510
         Picture         =   "FrmCombVincGemsS.frx":1D68
         Stretch         =   -1  'True
         Top             =   240
         Width           =   945
      End
      Begin VB.Image Image3 
         BorderStyle     =   1  'Fixed Single
         Height          =   930
         Left            =   7260
         Picture         =   "FrmCombVincGemsS.frx":870E
         Stretch         =   -1  'True
         Top             =   900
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
         Caption         =   "vbHourglassvbHourglass"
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
         Picture         =   "FrmCombVincGemsS.frx":C00A
         Stretch         =   -1  'True
         Top             =   210
         Width           =   1845
      End
   End
End
Attribute VB_Name = "FrmCombVincGemsS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    CarregaDatas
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
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDataMin = TblCons("Data")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT MAX(G.Data) AS Data" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDataMax = TblCons("Data")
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
    CarregaLista
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub CarregaLista()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Lista.Clear
    '*****************************************************************************************************************************
    
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " G.Data," + Chr(13)
    SQL = SQL + " G.Documento||'-'||G.DocumentoEspecie AS Documento," + Chr(13)
    SQL = SQL + " I.Produto," + Chr(13)
    SQL = SQL + " P.Nome," + Chr(13)
    SQL = SQL + " I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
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
    SQL = SQL + " AND   I.Produto IN (SELECT Codigo FROM CadProduto WHERE ANP IS NOT NULL)" + Chr(13)
    If OptSel(0).Value = True Then
       SQL = SQL + " AND  C.Registro NOT IN (SELECT Registro FROM CombVincGems)" + Chr(13)
    End If
    If OptSel(1).Value = True Then
       SQL = SQL + " AND  C.Registro IN (SELECT Registro FROM CombVincGems)" + Chr(13)
    End If
    SQL = SQL + " ORDER BY G.Data,G.Registro,I.Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Transfer = ""
End Sub


