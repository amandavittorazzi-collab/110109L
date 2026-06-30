VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContSpedTabDinamicaPrCsllVinc 
   Caption         =   "Vincular Plano de Contas a Tabela Dinâmica-Presumido-Calculo CSLL (P500)"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmContSpedTabDinamicaPrCsllVinc.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin Threed.SSCommand CmdNaoVinculado 
         Height          =   285
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Não Vinculados"
         Top             =   120
         Width           =   255
         _Version        =   65536
         _ExtentX        =   450
         _ExtentY        =   503
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmContSpedTabDinamicaPrCsllVinc.frx":08CA
      End
      Begin VB.ListBox ListaReferencial 
         Height          =   5520
         Left            =   5700
         TabIndex        =   2
         Top             =   400
         Width           =   5700
      End
      Begin VB.ListBox ListaPlano 
         Height          =   5520
         Left            =   0
         TabIndex        =   1
         Top             =   400
         Width           =   5700
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   345
         Left            =   10740
         TabIndex        =   6
         ToolTipText     =   "FECHAR E SAIR"
         Top             =   6000
         Width           =   660
         _Version        =   65536
         _ExtentX        =   1164
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmContSpedTabDinamicaPrCsllVinc.frx":0E64
      End
      Begin Threed.SSCommand CmdVincular 
         Height          =   345
         Left            =   60
         TabIndex        =   4
         ToolTipText     =   "VINCULAR AO PLANO DE CONTAS"
         Top             =   6000
         Width           =   8650
         _Version        =   65536
         _ExtentX        =   15258
         _ExtentY        =   609
         _StockProps     =   78
         Caption         =   "&Vincular ao Plano de Contas"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Picture         =   "FrmContSpedTabDinamicaPrCsllVinc.frx":13FE
      End
      Begin Threed.SSCommand CmdDesvincular 
         Height          =   345
         Left            =   8750
         TabIndex        =   5
         ToolTipText     =   "DESVINCULAR AO PLANO DE CONTAS"
         Top             =   6000
         Width           =   1950
         _Version        =   65536
         _ExtentX        =   3440
         _ExtentY        =   609
         _StockProps     =   78
         Caption         =   "&Desvincular"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Picture         =   "FrmContSpedTabDinamicaPrCsllVinc.frx":141A
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   30
         TabIndex        =   3
         Top             =   150
         Width           =   11370
      End
   End
End
Attribute VB_Name = "FrmContSpedTabDinamicaPrCsllVinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    CarregaPlanos
End Sub
Private Sub CarregaPlanos()
    Screen.MousePointer = vbHourglass
    '----------------------------
    ListaPlano.Clear
    ListaReferencial.Clear
    '----------------------------
    SQL = "SELECT Classificacao,Descricao,Redutor " + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           ListaPlano.AddItem (Left(MLeftSt(TblCons("Classificacao"), 13) + " " + TblCons("Descricao") + Space(120), 120) + TblCons("Redutor"))
           TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '----------------------------
    SQL = "SELECT Codigo,Descricao " + Chr(13)
    SQL = SQL + " FROM ContSpedTabDinamicaPrCsll" + Chr(13)
    SQL = SQL + " ORDER BY TO_NUMBER(Codigo)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           ListaReferencial.AddItem (MLeftSt(TblCons("Codigo"), 6) + " " + TblCons("Descricao"))
           TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub CmdNaoVinculado_Click()
    SQL = " SELECT MIN(Classificacao) AS Classificacao" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + " AND  (CtaDinamicaPrCsll IS NULL" + Chr(13)
    SQL = SQL + "       OR CtaDinamicaPrCsll NOT IN (SELECT Codigo FROM ContSpedTabDinamicaPrCsll)" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MNull(TblCons("Classificacao")) = "" Then GoTo 1000
    For A = 0 To ListaPlano.ListCount - 1
        If Trim(TblCons("Classificacao")) = Trim(Left(ListaPlano.List(A), 13)) Then
            ListaPlano.ListIndex = A
            ListaPlano.TopIndex = A
            Exit For
        End If
    Next A
1000
   Set TblCons = Nothing
End Sub
Private Sub ListaPlano_Click()
    If ListaPlano.ListCount > 0 Then
        PosListIndex = ListaReferencial.ListIndex
        If PosListIndex < 0 Then
           PosListIndex = 0
        End If
        SQL = "SELECT CtaDinamicaPrCsll " + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Redutor = " + MSqlStr(Right(ListaPlano.List(ListaPlano.ListIndex), 7)) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           If MNull(TblCons("CtaDinamicaPrCsll")) <> "" Then
              For A = 0 To ListaReferencial.ListCount - 1
                  If Trim(TblCons("CtaDinamicaPrCsll")) = Trim(Left(ListaReferencial.List(A), 6)) Then
                     ListaReferencial.ListIndex = A
                     ListaReferencial.TopIndex = A
                     Set TblCons = Nothing
                     LblNavegacao.BackColor = &H8000&
                     GoTo 1000
                  End If
              Next A
              ListaReferencial.ListIndex = -1
              ListaReferencial.TopIndex = 0
              LblNavegacao.BackColor = &H8000000D
              GoTo 1000
           Else
              ListaReferencial.ListIndex = PosListIndex
              ListaReferencial.TopIndex = PosListIndex
              Set TblCons = Nothing
              LblNavegacao.BackColor = &HC0&
              GoTo 1000
           End If
        End If
        Set TblCons = Nothing
    End If
1000
    If ListaReferencial.ListIndex < 0 Then Exit Sub
    LblNavegacao = MMsn(Trim(Mid(Left(ListaPlano.List(ListaPlano.ListIndex), 120), InStr(ListaPlano.List(ListaPlano.ListIndex), " "))), 3) + "  X  " + MMsn(Left(Trim(Mid(ListaReferencial.List(ListaReferencial.ListIndex), InStr(ListaReferencial.List(ListaReferencial.ListIndex), " "))), 50), 3)
End Sub
Private Sub ListaReferencial_Click()
    If ListaPlano.ListIndex < 0 Or ListaReferencial.ListIndex < 0 Then Exit Sub
    LblNavegacao = MMsn(Trim(Mid(Left(ListaPlano.List(ListaPlano.ListIndex), 120), InStr(ListaPlano.List(ListaPlano.ListIndex), " "))), 3) + "  X  " + MMsn(Left(Trim(Mid(ListaReferencial.List(ListaReferencial.ListIndex), InStr(ListaReferencial.List(ListaReferencial.ListIndex), " "))), 50), 3)
End Sub
Private Sub CmdVincular_Click()
    If ListaPlano.ListIndex < 0 Or ListaReferencial.ListIndex < 0 Then Exit Sub
    Redutor = Right(ListaPlano.List(ListaPlano.ListIndex), 7)
    Codigo = Trim(Left(ListaReferencial.List(ListaReferencial.ListIndex), 6))
    SQL = "UPDATE ContPlano SET " + Chr(13)
    SQL = SQL + " CtaDinamicaPrCsll = " + MSqlStr(Codigo) + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(Redutor)
    AbreTabela.SqlSELECT (SQL)
    LblNavegacao.BackColor = &H8000&
    MsgBox "VINCULADO COM SUCESSO ...", , "Atenção !!!"
End Sub
Private Sub CmdDesvincular_Click()
    If ListaPlano.ListIndex < 0 Or ListaReferencial.ListIndex < 0 Then Exit Sub
    Redutor = Right(ListaPlano.List(ListaPlano.ListIndex), 7)
    Codigo = Trim(Left(ListaReferencial.List(ListaReferencial.ListIndex), 6))
    SQL = "UPDATE ContPlano SET " + Chr(13)
    SQL = SQL + " CtaDinamicaPrCsll = NULL" + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(Redutor)
    AbreTabela.SqlSELECT (SQL)
    LblNavegacao.BackColor = &HC0&
    MsgBox "DESVINCULADO COM SUCESSO ...", , "Atenção !!!"
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
