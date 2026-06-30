VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContTravamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Travamento de Sistemas"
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
   Icon            =   "FrmContTravamento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11192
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
      Begin VB.Frame Frame2 
         Height          =   3500
         Left            =   6570
         TabIndex        =   2
         Top             =   200
         Width           =   4700
         Begin VB.PictureBox CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2190
            Picture         =   "FrmContTravamento.frx":08CA
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   5
            ToolTipText     =   "Selecionar Todos"
            Top             =   1470
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2190
            Picture         =   "FrmContTravamento.frx":0A94
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   1770
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2790
            Left            =   2550
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   495
            Width           =   2050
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
            Height          =   2790
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   4
            Top             =   495
            Width           =   2050
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2550
            TabIndex        =   7
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   3
            Top             =   240
            Width           =   2055
         End
      End
      Begin VB.Frame Frame1 
         ForeColor       =   &H000000C0&
         Height          =   885
         Left            =   180
         TabIndex        =   9
         Top             =   3960
         Width           =   11115
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   390
            Left            =   5880
            MaxLength       =   10
            TabIndex        =   11
            Top             =   300
            Width           =   1845
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Considerar Carregado até :"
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
            Left            =   2610
            TabIndex        =   10
            Top             =   330
            Width           =   2580
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6630
         Picture         =   "FrmContTravamento.frx":0C5E
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   5160
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Travar"
         Height          =   1000
         Left            =   750
         Picture         =   "FrmContTravamento.frx":1528
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   5160
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3500
         Left            =   150
         TabIndex        =   1
         Top             =   200
         Width           =   6330
         _Version        =   65536
         _ExtentX        =   11165
         _ExtentY        =   6174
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
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            Caption         =   $"FrmContTravamento.frx":1DF2
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   1095
            Left            =   300
            TabIndex        =   14
            Top             =   2280
            Width           =   5715
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1935
            Left            =   2190
            Picture         =   "FrmContTravamento.frx":1EAC
            Stretch         =   -1  'True
            Top             =   210
            Width           =   2055
         End
         Begin VB.Label LblMsn 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   48
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   180
            TabIndex        =   15
            Top             =   2250
            Width           =   5985
         End
      End
   End
End
Attribute VB_Name = "FrmContTravamento"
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
    TxtData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    '****************************************************************************************************************************
    LblMsn.Visible = False
    LblMns.Visible = True
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    Posicao = ListaEmpresa.ListIndex
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresa.ListCount - 1 Then Posicao = ListaEmpresa.ListCount - 1
    ListaEmpresa.ListIndex = Posicao
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Posicao = ListaEmpresaSelecionado.ListIndex
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresaSelecionado.ListCount - 1 Then Posicao = ListaEmpresaSelecionado.ListCount - 1
    ListaEmpresaSelecionado.ListIndex = Posicao
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub

Private Sub CmdOK_Click()
    '****************************************************************************************************************************
    LblMsn.Visible = True
    LblMns.Visible = False
    '****************************************************************************************************************************
    MsgSair = MsgBox("Deseja realmente considerar como lançados na" + Chr(13) + Chr(13) + "Contabilidade até a Data " + TxtData + " ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
       Screen.MousePointer = vbHourglass
       '****************************************************************************************************************************
       LblMsn.Caption = "GEMS"
       DoEvents
       '****************************************************************************************************************************
       SQL = "UPDATE EstGems SET " + Chr(13)
       SQL = SQL + " RegContabil = " + AspTip + "9999999999" + AspTip
       SQL = SQL + " WHERE  " + Chr(13)
       SQL = SQL + " Data < = " + MSqlDat(TxtData) + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " Empresa IN("
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
           SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
           If A <> ListaEmpresaSelecionado.ListCount - 1 Then SQL = SQL + ","
       Next A
       SQL = SQL + ")" + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " RegContabil IS NULL" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       '****************************************************************************************************************************
       LblMsn.Caption = "FINANCEIRO"
       DoEvents
       '****************************************************************************************************************************
       SQL = "UPDATE FinMovimento SET " + Chr(13)
       SQL = SQL + " RegContabil = " + AspTip + "9999999999" + AspTip
       SQL = SQL + " WHERE  " + Chr(13)
       SQL = SQL + " Data < = " + MSqlDat(TxtData) + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " Empresa IN("
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
           SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
           If A <> ListaEmpresaSelecionado.ListCount - 1 Then SQL = SQL + ","
       Next A
       SQL = SQL + ")" + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " RegContabil IS NULL" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       '****************************************************************************************************************************
       LblMsn.Caption = "VENDAS"
       DoEvents
       '****************************************************************************************************************************
       SQL = "UPDATE VendaPedido SET " + Chr(13)
       SQL = SQL + " RegContabil = " + AspTip + "9999999999" + AspTip
       SQL = SQL + " WHERE  " + Chr(13)
       SQL = SQL + " DataPedido < = " + MSqlDat(TxtData) + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " Empresa IN("
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
           SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
           If A <> ListaEmpresaSelecionado.ListCount - 1 Then SQL = SQL + ","
       Next A
       SQL = SQL + ")" + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " RegContabil IS NULL" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       '****************************************************************************************************************************
       LblMsn.Caption = "ECF"
       DoEvents
       '****************************************************************************************************************************
       SQL = "UPDATE VendaEcf SET " + Chr(13)
       SQL = SQL + " RegContabil = " + AspTip + "9999999999" + AspTip
       SQL = SQL + " WHERE  " + Chr(13)
       SQL = SQL + " Data < = " + MSqlDat(TxtData) + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " Empresa IN("
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
           SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
           If A <> ListaEmpresaSelecionado.ListCount - 1 Then SQL = SQL + ","
       Next A
       SQL = SQL + ")" + Chr(13)
       SQL = SQL + " AND  " + Chr(13)
       SQL = SQL + " RegContabil IS NULL" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       '****************************************************************************************************************************
       LblMsn.Visible = False
       LblMns.Visible = True
       '****************************************************************************************************************************
       Screen.MousePointer = 0
    End If
End Sub
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    If TxtData <> "" Then
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons("OK") <> 0 Then
        MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub


