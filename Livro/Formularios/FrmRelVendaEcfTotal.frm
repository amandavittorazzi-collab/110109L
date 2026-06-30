VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelVendaEcfTotal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório Totalizados de Ecfs"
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
   Icon            =   "FrmRelVendaEcfTotal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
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
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4590
         TabIndex        =   10
         Top             =   180
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   10821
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
         Begin VB.CommandButton CmdRegistroFiltro 
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   3600
            Width           =   350
         End
         Begin VB.CommandButton CmdEcfFiltro 
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":0894
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   1800
            Width           =   350
         End
         Begin VB.CommandButton CmdEmpresaFiltro 
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":0E1E
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   750
            Width           =   350
         End
         Begin VB.CommandButton CmdEcfNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":13A8
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   1500
            Width           =   350
         End
         Begin VB.CommandButton CmdEcfTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":1572
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   1200
            Width           =   350
         End
         Begin VB.CommandButton CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":173C
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   150
            Width           =   350
         End
         Begin VB.CommandButton CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":1906
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   450
            Width           =   350
         End
         Begin VB.CommandButton CmdRegistroNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":1AD0
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   3300
            Width           =   350
         End
         Begin VB.CommandButton CmdRegistroTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelVendaEcfTotal.frx":1C9A
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   3000
            Width           =   350
         End
         Begin VB.ListBox ListaRegistro 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3525
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   26
            Top             =   2295
            Width           =   3000
         End
         Begin VB.ListBox ListaRegistroSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3525
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   2295
            Width           =   3000
         End
         Begin VB.ListBox ListaEcfSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   1330
            Width           =   3000
         End
         Begin VB.ListBox ListaEcf 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   1330
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   400
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   400
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "REGISTRO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   25
            Top             =   2055
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   30
            Top             =   2055
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   23
            Top             =   1100
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ECF"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   18
            Top             =   1100
            Width           =   3000
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   16
            Top             =   150
            Width           =   3000
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   11
            Top             =   150
            Width           =   3000
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2130
         Top             =   5800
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   4965
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   8758
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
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
            Height          =   4020
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   180
            TabIndex        =   32
            Top             =   4500
            Width           =   4035
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   450
         Left            =   3090
         TabIndex        =   9
         ToolTipText     =   "Sair"
         Top             =   5820
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelVendaEcfTotal.frx":1E64
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   150
         TabIndex        =   8
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5820
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelVendaEcfTotal.frx":217E
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   465
         Left            =   120
         TabIndex        =   3
         Top             =   5160
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7761
         _ExtentY        =   820
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1095
            MaxLength       =   10
            TabIndex        =   5
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2795
            MaxLength       =   10
            TabIndex        =   7
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            Height          =   195
            Left            =   195
            TabIndex        =   4
            Top             =   150
            Width           =   435
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2595
            TabIndex        =   6
            Top             =   150
            Width           =   105
         End
      End
   End
End
Attribute VB_Name = "FrmRelVendaEcfTotal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Dim Dba As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Relatorios
    Me.Show
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    CarregaEmpresa
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    If InStr(Nome, "(FISCO)") <> 0 Then Dba = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 40))
    TxtDataMin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtDataMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtDataMin.SetFocus
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDataMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    If Left(TxtDataMin, 2) = "00" Then TxtDataMin = TblWorkEmp("Empresa") + Mid(TxtDataMin, 3)
    CarregaEmpresa
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaEmpresa.SetFocus: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDataMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    If Left(TxtDataMax, 2) = "00" Then TxtDataMax = TblWorkEmp("Empresa") + Mid(TxtDataMax, 3)
    CarregaEmpresa
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESAS *********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    ListaEcf.Clear
    ListaEcfSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM VendaEcf "
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    If Dba = False Then
        SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Empresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Fantasia FROM CadEmpresa "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + AspTip + TblCons("Empresa") + AspTip
            Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
            If TblCons("Empresa") <> TblWorkEmp("Empresa") Then
                ListaEmpresa.AddItem (TblCons("Empresa") + "-" + TblConsEcf("Fantasia"))
            Else
                ListaEmpresaSelecionado.AddItem (TblCons("Empresa") + "-" + TblConsEcf("Fantasia"))
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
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
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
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
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdEmpresaTodos_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdEmpresaNenhum_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub CmdEmpresaFiltro_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbInformation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    CarregaEcf
End Sub
'*********************************************************************************************************************************
'************************************************** ECF **************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEcf()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEcf.Clear
    ListaEcfSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Ecf FROM VendaEcf "
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    If Dba = False Then
        SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    End If
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " GROUP BY Ecf"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEcf.AddItem (TblCons("Ecf"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaEcf_DblClick()
    Lista = ListaEcf
    If Lista = "" Then Exit Sub
    ListaEcfSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEcf.ListCount - 1
        If ListaEcf.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEcf.List(A)
        End If
    Next A
    ListaEcf.Clear
    For A = 1 To AA
        ListaEcf.AddItem (Cpo(A))
    Next A
    ListaEcf.SetFocus
End Sub
Private Sub ListaEcfSelecionado_DblClick()
    Lista = ListaEcfSelecionado
    If Lista = "" Then Exit Sub
    ListaEcf.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        If ListaEcfSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEcfSelecionado.List(A)
        End If
    Next A
    ListaEcfSelecionado.Clear
    For A = 1 To AA
        ListaEcfSelecionado.AddItem (Cpo(A))
    Next A
    ListaEcfSelecionado.SetFocus
End Sub
Private Sub CmdEcfTodos_Click()
    For A = 0 To ListaEcf.ListCount - 1
        ListaEcfSelecionado.AddItem (ListaEcf.List(A))
    Next A
    ListaEcf.Clear
    ListaEcfSelecionado.SetFocus
End Sub
Private Sub CmdEcfNenhum_Click()
    For A = 0 To ListaEcfSelecionado.ListCount - 1
        ListaEcf.AddItem (ListaEcfSelecionado.List(A))
    Next A
    ListaEcfSelecionado.Clear
    ListaEcf.SetFocus
End Sub
Private Sub CmdEcfFiltro_Click()
    If ListaEcfSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma ECF ...", vbInformation, "Atenção ! ! !"
        ListaEcf.SetFocus
        Exit Sub
    End If
    CarregaRegistro
End Sub
'*********************************************************************************************************************************
'************************************************** REGISTRO *********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRegistro()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    If ListaEcfSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf "
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    If Dba = False Then
        SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    End If
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEcfSelecionado, 2, "L", False, "Ecf") + Chr(13)
    SQL = SQL + " GROUP BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaRegistro.AddItem (TblCons("Registro"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaRegistro_DblClick()
    Lista = ListaRegistro
    If Lista = "" Then Exit Sub
    ListaRegistroSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaRegistro.ListCount - 1
        If ListaRegistro.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaRegistro.List(A)
        End If
    Next A
    ListaRegistro.Clear
    For A = 1 To AA
        ListaRegistro.AddItem (Cpo(A))
    Next A
    ListaRegistro.SetFocus
End Sub
Private Sub ListaRegistroSelecionado_DblClick()
    Lista = ListaRegistroSelecionado
    If Lista = "" Then Exit Sub
    ListaRegistro.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
        If ListaRegistroSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaRegistroSelecionado.List(A)
        End If
    Next A
    ListaRegistroSelecionado.Clear
    For A = 1 To AA
        ListaRegistroSelecionado.AddItem (Cpo(A))
    Next A
    ListaRegistroSelecionado.SetFocus
End Sub
Private Sub CmdRegistroTodos_Click()
    For A = 0 To ListaRegistro.ListCount - 1
        ListaRegistroSelecionado.AddItem (ListaRegistro.List(A))
    Next A
    ListaRegistro.Clear
    ListaRegistroSelecionado.SetFocus
End Sub
Private Sub CmdRegistroNenhum_Click()
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
        ListaRegistro.AddItem (ListaRegistroSelecionado.List(A))
    Next A
    ListaRegistroSelecionado.Clear
    ListaRegistro.SetFocus
End Sub
Private Sub CmdRegistroFiltro_Click()
    If ListaRegistroSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Registro ...", vbInformation, "Atenção ! ! !"
        ListaRegistro.SetFocus
        Exit Sub
    End If
    CmdImpOK.SetFocus
End Sub
Private Sub CmdImpOK_Click()
    If ListaRegistroSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Registro ...", vbInformation, "Atenção ! ! !"
        ListaRegistro.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".VendaEcfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".VendaEcfRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  VendaEcf " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    If Dba = False Then
        SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    End If
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEcfSelecionado, 2, "L", False, "Ecf") + Chr(13)
    SQL = SQL + PLstSel("A", ListaRegistroSelecionado, 8, "L", False, "Registro") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Titulo = Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 40)
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    TxtDataMin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtDataMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
