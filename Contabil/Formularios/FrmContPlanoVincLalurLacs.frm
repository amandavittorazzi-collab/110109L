VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContPlanoVincLalurLacs 
   Caption         =   "Vincular Plano de Contas ao Lalur e Lacs"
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
   Icon            =   "FrmContPlanoVincLalurLacs.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin VB.TextBox TxtAnt 
         Height          =   315
         Left            =   4290
         TabIndex        =   3
         Top             =   5700
         Width           =   285
      End
      Begin VB.TextBox TxtPos 
         Height          =   315
         Left            =   4740
         TabIndex        =   9
         Top             =   5730
         Width           =   285
      End
      Begin VB.TextBox TxtLacsB 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   10600
         TabIndex        =   8
         ToolTipText     =   "Marcar para aparecer no Demonstrativo B"
         Top             =   5670
         Width           =   255
      End
      Begin VB.TextBox TxtLacs 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   9450
         TabIndex        =   7
         ToolTipText     =   "(A)dição  (E)xclusão   (P)Compensação de Prejuízo   (L)ucro"
         Top             =   5670
         Width           =   255
      End
      Begin VB.TextBox TxtLalurB 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8300
         TabIndex        =   6
         ToolTipText     =   "Marcar para aparecer no Demonstrativo B"
         Top             =   5670
         Width           =   255
      End
      Begin VB.TextBox TxtLalur 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   7150
         TabIndex        =   5
         ToolTipText     =   "(A)dição  (E)xclusão   (P)Compensação de Prejuízo   (L)ucro"
         Top             =   5670
         Width           =   255
      End
      Begin VB.ListBox ListaPlano 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5175
         Left            =   30
         Sorted          =   -1  'True
         TabIndex        =   2
         ToolTipText     =   "Duplo Click Igualar a Próxima"
         Top             =   360
         Width           =   11355
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   345
         Left            =   60
         TabIndex        =   10
         ToolTipText     =   "FECHAR E SAIR"
         Top             =   6000
         Width           =   11340
         _Version        =   65536
         _ExtentX        =   20002
         _ExtentY        =   609
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "FrmContPlanoVincLalurLacs.frx":08CA
      End
      Begin VB.Image CmdGravar 
         Height          =   255
         Left            =   11100
         Picture         =   "FrmContPlanoVincLalurLacs.frx":0E64
         Stretch         =   -1  'True
         ToolTipText     =   "Gravar"
         Top             =   5670
         Width           =   225
      End
      Begin VB.Label LblMsn 
         BackColor       =   &H00C0FFFF&
         Caption         =   "CLASSIFICACAO   DESCRIÇÃO                                   LALUR A    LALUR B     LACS A     LACS B"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   80
         TabIndex        =   4
         Top             =   5670
         Width           =   11300
      End
      Begin VB.Label LblNavegacao 
         BackColor       =   &H8000000D&
         Caption         =   "CLASSIFICACAO   DESCRIÇÃO                                        LALUR A    LALUR B     LACS A     LACS B"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   30
         TabIndex        =   1
         Top             =   150
         Width           =   11350
      End
   End
End
Attribute VB_Name = "FrmContPlanoVincLalurLacs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ClassificacaoBase As String
Dim LstPos As Integer
Dim Palavra As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    LblMsn = Left(LblNavegacao, 54) + Mid(LblNavegacao, 61)
    CarregaPlanos
    TxtAnt.Top = 8000
    TxtPos.Top = 8000
End Sub
Private Sub CarregaPlanos()
    Screen.MousePointer = vbHourglass
    '----------------------------
    ListaPlano.Clear
    '----------------------------
    SQL = "SELECT Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " DECODE(Elementar,'B','',NVL(Lalur,'-')) AS Lalur, " + Chr(13)
    SQL = SQL + " DECODE(Elementar,'B','',NVL(LalurB,'-')) AS LalurB, " + Chr(13)
    SQL = SQL + " DECODE(Elementar,'B','',NVL(Lacs,'-')) AS Lacs, " + Chr(13)
    SQL = SQL + " DECODE(Elementar,'B','',NVL(LacsB,'-')) AS LacsB " + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           Ms = MLeftSt(TblCons("Classificacao"), 13) + " "
           Ms = Ms + MLeftSt(TblCons("Descricao"), 53) + " "
           Ms = Ms + MLeftSt(TblCons("Lalur"), 10) + " "
           Ms = Ms + MLeftSt(TblCons("LalurB"), 10) + " "
           Ms = Ms + MLeftSt(TblCons("Lacs"), 10) + " "
           Ms = Ms + MLeftSt(TblCons("LacsB"), 10) + " "
           ListaPlano.AddItem (Left(Ms + Space(120), 120) + TblCons("Redutor"))
           TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '----------------------------
    Screen.MousePointer = 0
End Sub
Private Sub ListaPlano_GotFocus()
    MensStatusBar "[F1]Ctas [PgUp]Ant [PgDown]Prx"
End Sub
Private Sub ListaPlano_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        Palavra = UCase(InputBox("Digite palavra completa ou abreviada" + vbCrLf + vbCrLf + vbCrLf + "LOCALIZAR NA LISTA", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        If Palavra = "" Then
          Exit Sub
        End If
        For A = ListaPlano.ListIndex To ListaPlano.ListCount - 1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
    If KeyCode = vbKeyPageUp And Palavra <> "" Then
        For A = ListaPlano.ListIndex - 1 To 0 Step -1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
    If KeyCode = vbKeyPageDown And Palavra <> "" Then
        For A = ListaPlano.ListIndex + 1 To ListaPlano.ListCount - 1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
End Sub
Private Sub ListaPlano_Click()
    Lst = ListaPlano.List(ListaPlano.ListIndex)
    ClassificacaoBase = Trim(Left(ListaPlano.List(ListaPlano.ListIndex), 13))
    LblMsn = Left(Lst, 54) + Mid(LblNavegacao, 61)
    TxtLalur = Mid(Lst, 69, 1)
    TxtLalurB = Mid(Lst, 80, 1)
    TxtLacs = Mid(Lst, 91, 1)
    TxtLacsB = Mid(Lst, 102, 1)
    TxtAnt.SetFocus
End Sub
Private Sub ListaPlanoRefresh()
    Lst = ClassificacaoBase
    If Len(Lst) <> 13 Then Exit Sub
    Redutor = Right(ClassificacaoBase, 7)
    SQL = "UPDATE ContPlano SET " + Chr(13)
    SQL = SQL + " Lalur = " + MSqlStr(MDecode(TxtLalur, "-", "", TxtLalur)) + " ," + Chr(13)
    SQL = SQL + " LalurB = " + MSqlStr(MDecode(TxtLalurB, "-", "", TxtLalurB)) + " ," + Chr(13)
    SQL = SQL + " Lacs = " + MSqlStr(MDecode(TxtLacs, "-", "", TxtLacs)) + " ," + Chr(13)
    SQL = SQL + " LacsB = " + MSqlStr(MDecode(TxtLacsB, "-", "", TxtLacsB)) + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(Redutor) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    
    SQL = "SELECT Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " NVL(Lalur,'-') AS Lalur, " + Chr(13)
    SQL = SQL + " NVL(LalurB,'-') AS LalurB, " + Chr(13)
    SQL = SQL + " NVL(Lacs,'-') AS Lacs, " + Chr(13)
    SQL = SQL + " NVL(LacsB,'-') AS LacsB " + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(Redutor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    
    If ListaPlano.ListIndex > 0 Then
        LstPos = ListaPlano.ListIndex
        ListaPlano.RemoveItem (ListaPlano.ListIndex)
        ListaPlano.Visible = False
        DoEvents
        Ms = MLeftSt(TblCons("Classificacao"), 13) + " "
        Ms = Ms + MLeftSt(TblCons("Descricao"), 53) + " "
        Ms = Ms + MLeftSt(TblCons("Lalur"), 10) + " "
        Ms = Ms + MLeftSt(TblCons("LalurB"), 10) + " "
        Ms = Ms + MLeftSt(TblCons("Lacs"), 10) + " "
        Ms = Ms + MLeftSt(TblCons("LacsB"), 10) + " "
        ListaPlano.AddItem (Left(Ms + Space(120), 120) + TblCons("Redutor"))
        ListaPlano.ListIndex = LstPos
        ListaPlano.Visible = True
        DoEvents
    End If
End Sub
Private Sub TxtLalur_DblClick()
    If TxtLalur = "-" Then TxtLalur = "A": GoTo 1000
    If TxtLalur = "A" Then TxtLalur = "E": GoTo 1000
    If TxtLalur = "E" Then TxtLalur = "P": GoTo 1000
    If TxtLalur = "P" Then TxtLalur = "L": GoTo 1000
    If TxtLalur = "L" Then TxtLalur = "-": GoTo 1000
1000
    TxtLalur.SelStart = 0
    TxtLalur.SelLength = Len(TxtLalur)
End Sub
Private Sub TxtLalur_GotFocus()
    TxtLalur.SelStart = 0
    TxtLalur.SelLength = Len(TxtLalur)
End Sub
Private Sub TxtLalur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        Palavra = UCase(InputBox("Digite palavra completa ou abreviada" + vbCrLf + vbCrLf + vbCrLf + "LOCALIZAR NA LISTA", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        If Palavra = "" Then
          Exit Sub
        End If
        For A = ListaPlano.ListIndex To ListaPlano.ListCount - 1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
    If KeyCode = vbKeyPageUp And Palavra <> "" Then
        For A = ListaPlano.ListIndex - 1 To 0 Step -1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
    If KeyCode = vbKeyPageDown And Palavra <> "" Then
        For A = ListaPlano.ListIndex + 1 To ListaPlano.ListCount - 1
            If InStr(ListaPlano.List(A), Palavra) <> 0 Then
               ListaPlano.ListIndex = A
               ListaPlano.TopIndex = A
               Exit Sub
            End If
        Next A
    End If
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyRight Then TxtLalurB.SetFocus
End Sub
Private Sub TxtLalur_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       TxtLalurB.SetFocus
       Exit Sub
    End If
    If Not (KeyAscii = Asc("A") Or KeyAscii = Asc("E") Or KeyAscii = Asc("P") Or KeyAscii = Asc("L") Or KeyAscii = Asc("-")) Then KeyAscii = 0: Exit Sub
    TxtLalurB.SetFocus
End Sub
Private Sub TxtLalur_LostFocus()
    TxtLalur = Left(TxtLalur, 1)
    LstPos = ListaPlano.ListIndex
End Sub
Private Sub TxtLalurB_DblClick()
    If TxtLalurB = "-" Then TxtLalurB = "X": GoTo 1000
    If TxtLalurB = "X" Then TxtLalurB = "-": GoTo 1000
1000
    TxtLalurB.SelStart = 0
    TxtLalurB.SelLength = Len(TxtLalurB)
End Sub
Private Sub TxtLalurB_GotFocus()
    TxtLalurB.SelStart = 0
    TxtLalurB.SelLength = Len(TxtLalurB)
End Sub
Private Sub TxtLalurB_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyLeft Then TxtAnt.SetFocus
    If KeyCode = vbKeyRight Then TxtLacs.SetFocus
End Sub
Private Sub TxtLalurB_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       TxtLacs.SetFocus
       Exit Sub
    End If
    If Not (KeyAscii = Asc("X") Or KeyAscii = Asc("-")) Then KeyAscii = 0: Exit Sub
    TxtLacs.SetFocus
End Sub
Private Sub TxtLalurB_LostFocus()
    TxtLalurB = Left(TxtLalurB, 1)
    LstPos = ListaPlano.ListIndex
End Sub
Private Sub TxtLacs_Click()
    If TxtLacs = "-" Then TxtLacs = "A": GoTo 1000
    If TxtLacs = "A" Then TxtLacs = "E": GoTo 1000
    If TxtLacs = "E" Then TxtLacs = "P": GoTo 1000
    If TxtLacs = "P" Then TxtLacs = "L": GoTo 1000
    If TxtLacs = "L" Then TxtLacs = "-": GoTo 1000
1000
    TxtLacs.SelStart = 0
    TxtLacs.SelLength = Len(TxtLacs)
End Sub
Private Sub TxtLacs_GotFocus()
    TxtLacs.SelStart = 0
    TxtLacs.SelLength = Len(TxtLacs)
End Sub
Private Sub TxtLacs_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyLeft Then TxtLalurB.SetFocus
    If KeyCode = vbKeyRight Then TxtLacsB.SetFocus
End Sub
Private Sub TxtLacs_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       TxtLacsB.SetFocus
       Exit Sub
    End If
    If Not (KeyAscii = Asc("A") Or KeyAscii = Asc("E") Or KeyAscii = Asc("P") Or KeyAscii = Asc("L") Or KeyAscii = Asc("-")) Then KeyAscii = 0: Exit Sub
    TxtLacsB.SetFocus
End Sub
Private Sub TxtLacs_LostFocus()
    TxtLacs = Left(TxtLacs, 1)
    LstPos = ListaPlano.ListIndex
End Sub
Private Sub TxtLacsB_Click()
    If TxtLacsB = "-" Then TxtLacsB = "X": GoTo 1000
    If TxtLacsB = "X" Then TxtLacsB = "-": GoTo 1000
1000
    TxtLacsB.SelStart = 0
    TxtLacsB.SelLength = Len(TxtLacsB)
End Sub
Private Sub TxtLacsB_GotFocus()
    TxtLacsB.SelStart = 0
    TxtLacsB.SelLength = Len(TxtLacsB)
End Sub
Private Sub TxtLacsB_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyLeft Then TxtLacs.SetFocus
    If KeyCode = vbKeyRight Then CmdGravar_Click
End Sub
Private Sub TxtLacsB_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       TxtPos.SetFocus
       Exit Sub
    End If
    If Not (KeyAscii = Asc("X") Or KeyAscii = Asc("-")) Then KeyAscii = 0: Exit Sub
    TxtPos.SetFocus
End Sub
Private Sub TxtLacsB_LostFocus()
    TxtLacsB = Left(TxtLacsB, 1)
    LstPos = ListaPlano.ListIndex
End Sub
'----------------------------
'----------------------------
'----------------------------
Private Sub TxtPos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyLeft Then TxtLacs.SetFocus
    If KeyCode = vbKeyRight Then CmdGravar_Click
End Sub
Private Sub TxtPos_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
       KeyAscii = 0
       ListaPlanoRefresh
       Proximo
       Exit Sub
    End If

End Sub
'----------------------------
'----------------------------
'----------------------------
Private Sub TxtAnt_GotFocus()
    TxtLalur.SetFocus
End Sub
Private Sub TxtAnt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdGravar_Click: Anterior: Anterior
    If KeyCode = vbKeyDown Then CmdGravar_Click
    If KeyCode = vbKeyLeft Then TxtLacs.SetFocus
    If KeyCode = vbKeyRight Then CmdGravar_Click
End Sub
Private Sub TxtAnt_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
       KeyAscii = 0
       ListaPlanoRefresh
       Proximo
       Exit Sub
    End If

End Sub
Private Sub TxtAnt_LostFocus()
    TxtLalur.SelStart = 0
    TxtLalur.SelLength = Len(TxtLalur)
End Sub
'----------------------------
'----------------------------
'----------------------------
Private Sub CmdGravar_Click()
    ListaPlanoRefresh
    Proximo
End Sub
'----------------------------
'----------------------------
'----------------------------
Private Sub CmdGravar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft Then TxtLacsB.SetFocus
    If KeyCode = vbKeyRight Then CmdGravar_Click: Proximo
End Sub
Private Sub CmdGravar_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
       ListaPlanoRefresh
    End If
End Sub
Private Sub Anterior()
1000
    If ListaPlano.ListIndex <> 0 Then
       ListaPlano.ListIndex = LstPos - 1
       LstPos = ListaPlano.ListIndex
    Else
       LstPos = ListaPlano.ListIndex
       Exit Sub
    End If
    Lst = Trim(Left(ListaPlano.List(ListaPlano.ListIndex), 13))
    If Len(Lst) <> 13 Then GoTo 1000
    TxtAnt.SetFocus
End Sub
Private Sub Proximo()
1000
    If ListaPlano.ListIndex <> ListaPlano.ListCount - 1 Then
       ListaPlano.ListIndex = LstPos + 1
       LstPos = ListaPlano.ListIndex
    Else
       LstPos = ListaPlano.ListIndex
       Exit Sub
    End If
    Lst = Trim(Left(ListaPlano.List(ListaPlano.ListIndex), 13))
    If Len(Lst) <> 13 Then GoTo 1000
    TxtAnt.SetFocus
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
