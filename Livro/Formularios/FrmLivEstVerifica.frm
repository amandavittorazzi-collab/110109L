VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivEstVerifica 
   Caption         =   "Verificador Diario das Movimentações"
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
   Icon            =   "FrmLivEstVerifica.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrameGeral 
      Height          =   6255
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin VB.Frame Frame3 
         Height          =   1485
         Left            =   5100
         TabIndex        =   16
         Top             =   150
         Width           =   3000
         Begin VB.CheckBox ChkTodosSetor 
            Caption         =   "Check1"
            Height          =   210
            Left            =   90
            TabIndex        =   21
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaSetor 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Style           =   1  'Checkbox
            TabIndex        =   17
            Top             =   420
            Width           =   2900
         End
         Begin VB.Label LblGrupo 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SETOR"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   18
            Top             =   150
            Width           =   2900
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1485
         Left            =   8150
         TabIndex        =   13
         Top             =   150
         Width           =   3000
         Begin VB.CheckBox ChkTodosGrupo 
            Caption         =   "Check1"
            Height          =   210
            Left            =   90
            TabIndex        =   20
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaGrupo 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Style           =   1  'Checkbox
            TabIndex        =   14
            Top             =   420
            Width           =   2900
         End
         Begin VB.Label LblSetor 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "GRUPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   15
            Top             =   150
            Width           =   2900
         End
      End
      Begin VB.ListBox ListaIrregular 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3360
         Left            =   150
         TabIndex        =   10
         Top             =   1900
         Width           =   11000
      End
      Begin VB.Frame Frame1 
         Height          =   1485
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   2175
         Begin VB.CheckBox ChkTodosEmpresa 
            Caption         =   "Check1"
            Height          =   210
            Left            =   90
            TabIndex        =   19
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   2
            Top             =   420
            Width           =   2055
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   3
            Top             =   150
            Width           =   2055
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10950
         Top             =   5940
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   7530
         TabIndex        =   4
         ToolTipText     =   "Sair"
         Top             =   5500
         Width           =   3705
         _Version        =   65536
         _ExtentX        =   6526
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstVerifica.frx":08CA
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   3840
         TabIndex        =   5
         ToolTipText     =   "Gerar Arquivo Texto"
         Top             =   5500
         Width           =   3705
         _Version        =   65536
         _ExtentX        =   6526
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstVerifica.frx":0BE4
      End
      Begin Threed.SSFrame FraData 
         Height          =   1485
         Left            =   2370
         TabIndex        =   6
         Top             =   150
         Width           =   2700
         _Version        =   65536
         _ExtentX        =   4762
         _ExtentY        =   2619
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
         Begin VB.CheckBox ChkNegativo 
            Caption         =   "Negativo"
            Height          =   225
            Left            =   1500
            TabIndex        =   25
            Top             =   1170
            Value           =   1  'Checked
            Width           =   1155
         End
         Begin VB.CheckBox ChkCusto 
            Caption         =   "Custo Inválido"
            Height          =   225
            Left            =   180
            TabIndex        =   24
            Top             =   1170
            Value           =   1  'Checked
            Width           =   1365
         End
         Begin VB.OptionButton OptSel 
            Caption         =   "Sintético"
            Height          =   210
            Index           =   1
            Left            =   1500
            TabIndex        =   23
            Top             =   840
            Value           =   -1  'True
            Width           =   1005
         End
         Begin VB.OptionButton OptSel 
            Caption         =   "Analítico"
            Height          =   210
            Index           =   0
            Left            =   180
            TabIndex        =   22
            Top             =   840
            Width           =   1005
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1370
            MaxLength       =   10
            TabIndex        =   8
            Top             =   420
            Width           =   1300
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   60
            MaxLength       =   10
            TabIndex        =   7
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
            TabIndex        =   12
            Top             =   150
            Width           =   2600
         End
      End
      Begin Threed.SSCommand CmdAnalisar 
         Height          =   600
         Left            =   150
         TabIndex        =   9
         ToolTipText     =   "Analisar"
         Top             =   5500
         Width           =   3705
         _Version        =   65536
         _ExtentX        =   6526
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstVerifica.frx":0EFE
      End
      Begin VB.Label LblTitulo 
         BackColor       =   &H8000000D&
         Caption         =   " EE  CÓDIGO NOME                                        DATA      QUANTIDADE UN     C.MÉDIO   OBSERVAÇÃO "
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
         Height          =   200
         Left            =   150
         TabIndex        =   11
         Top             =   1700
         Width           =   11000
      End
   End
End
Attribute VB_Name = "FrmLivEstVerifica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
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
    '****************************************************************************************************************************
    ListaSetor.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadProdutoSetor ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaSetor.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    ListaSetor.ListIndex = -1
    ListaSetor.TopIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    TxtDatMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDatMax = MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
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
Private Sub ChkTodosGrupo_Click()
    ListaGrupo.Visible = False
    If ChkTodosGrupo.Value = 1 Then
        For ALoop = 0 To ListaGrupo.ListCount - 1
            ListaGrupo.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaGrupo.ListCount - 1
            ListaGrupo.Selected(ALoop) = False
        Next ALoop
    End If
    ListaGrupo.ListIndex = -1
    ListaGrupo.TopIndex = 0
    ListaGrupo.Visible = True
End Sub
Private Sub ChkTodosSetor_Click()
    ListaSetor.Visible = False
    If ChkTodosSetor.Value = 1 Then
        For ALoop = 0 To ListaSetor.ListCount - 1
            ListaSetor.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaSetor.ListCount - 1
            ListaSetor.Selected(ALoop) = False
        Next ALoop
    End If
    ListaSetor.ListIndex = -1
    ListaSetor.TopIndex = 0
    ListaSetor.Visible = True
End Sub
Private Sub ListaSetor_Click()
    '****************************************************************************************************************************
    ListaGrupo.Clear
    '****************************************************************************************************************************
    ChkTodosGrupo.Value = Unchecked
    '****************************************************************************************************************************
    If PLstCount(ListaSetor) = 0 Then Exit Sub
    SQL = " SELECT * FROM CadProdutoGrupo" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT Grupo FROM CadProduto"
    SQL = SQL + "                  " + PLstSel("W", ListaSetor, 2, "L", True, "Setor") + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " ORDER BY Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaGrupo.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    ListaGrupo.ListIndex = 0
    ListaGrupo.TopIndex = 0
End Sub
Private Sub CmdAnalisar_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbExclamation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaGrupo) = 0 Then
        MsgBox "Selecione pelo menos um Grupo ...", vbExclamation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaSetor) = 0 Then
        MsgBox "Selecione pelo menos um Setor ...", vbExclamation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If ChkCusto.Value = 0 And ChkNegativo.Value = 0 Then
        MsgBox "Selecione Custo e/ou Negativo ...", vbExclamation, "Atenção ! ! !"
        ChkCusto.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    ListaIrregular.Clear
    '****************************************************************************************************************************
    If OptSel(0).Value = True Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " L.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " L.Produto AS Produto," + Chr(13)
        SQL = SQL + " P.Nome AS Nome," + Chr(13)
        SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
        SQL = SQL + " L.Data AS Data," + Chr(13)
        SQL = SQL + " L.Final AS Final," + Chr(13)
        SQL = SQL + " L.FinalCm AS FinalCm," + Chr(13)
        SQL = SQL + " P.Setor AS Setor," + Chr(13)
        SQL = SQL + " S.Nome AS SetorNome," + Chr(13)
        SQL = SQL + " P.Grupo AS Grupo," + Chr(13)
        SQL = SQL + " G.Nome AS GrupoNome" + Chr(13)
        SQL = SQL + " FROM LivEstMovimento L,CadProduto P,CadProdutoSetor S,CadProdutoGrupo G" + Chr(13)
        SQL = SQL + " WHERE  L.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND    P.Setor = S.Codigo" + Chr(13)
        SQL = SQL + " AND    P.Grupo = G.Codigo" + Chr(13)
        SQL = SQL + " AND   (L.Empresa,L.Produto) NOT IN (SELECT Empresa,Codigo From LivEstMixFiscal)"
        SQL = SQL + " AND    L.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "L.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaGrupo, 5, "L", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", ListaSetor, 2, "L", True, "P.Setor") + Chr(13)
        If ChkCusto.Value = 1 And ChkNegativo.Value = 0 Then
           SQL = SQL + " AND ((Final > 0 AND FinalCm < = 0))" + Chr(13)
        End If
        If ChkCusto.Value = 0 And ChkNegativo.Value = 1 Then
           SQL = SQL + " AND (Final < 0)" + Chr(13)
        End If
        If ChkCusto.Value = 1 And ChkNegativo.Value = 1 Then
           SQL = SQL + " AND (Final < 0 OR (Final > 0 AND FinalCm < = 0))" + Chr(13)
        End If
        SQL = SQL + " ORDER BY P.Setor,G.Nome,P.Grupo,P.Nome,L.Produto,L.Empresa,L.Registro" + Chr(13)
    Else
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " L.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " L.Produto AS Produto," + Chr(13)
        SQL = SQL + " P.Nome AS Nome," + Chr(13)
        SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
        SQL = SQL + " MIN(L.Data) AS Data," + Chr(13)
        SQL = SQL + " MIN(L.Final) AS Final," + Chr(13)
        SQL = SQL + " MIN(L.FinalCm) AS FinalCm," + Chr(13)
        SQL = SQL + " P.Setor AS Setor," + Chr(13)
        SQL = SQL + " S.Nome AS SetorNome," + Chr(13)
        SQL = SQL + " P.Grupo AS Grupo," + Chr(13)
        SQL = SQL + " G.Nome AS GrupoNome" + Chr(13)
        SQL = SQL + " FROM LivEstMovimento L,CadProduto P,CadProdutoSetor S,CadProdutoGrupo G" + Chr(13)
        SQL = SQL + " WHERE  L.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND    P.Setor = S.Codigo" + Chr(13)
        SQL = SQL + " AND    P.Grupo = G.Codigo" + Chr(13)
        SQL = SQL + " AND   (L.Empresa,L.Produto) NOT IN (SELECT Empresa,Codigo From LivEstMixFiscal)" + Chr(13)
        SQL = SQL + " AND    L.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "L.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaGrupo, 5, "L", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", ListaSetor, 2, "L", True, "P.Setor") + Chr(13)
        If ChkCusto.Value = 1 And ChkNegativo.Value = 0 Then
           SQL = SQL + " AND ((Final > 0 AND FinalCm < = 0))" + Chr(13)
        End If
        If ChkCusto.Value = 0 And ChkNegativo.Value = 1 Then
           SQL = SQL + " AND (Final < 0)" + Chr(13)
        End If
        If ChkCusto.Value = 1 And ChkNegativo.Value = 1 Then
           SQL = SQL + " AND (Final < 0 OR (Final > 0 AND FinalCm < = 0))" + Chr(13)
        End If
        SQL = SQL + " GROUP BY L.Empresa,L.Produto,P.Nome,P.Unidade,P.Setor,S.Nome,P.Grupo,G.Nome" + Chr(13)
        
        SQL = SQL + " ORDER BY P.Setor,G.Nome,P.Grupo,P.Nome,L.Produto,L.Empresa" + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        AC_Setor = ""
        AC_Grupo = ""
        While Not (TblCons.EOF)
            If AC_Setor <> "SETOR : " + TblCons("Setor") + "-" + TblCons("SetorNome") Then
               AC_Setor = "SETOR : " + TblCons("Setor") + "-" + TblCons("SetorNome")
               ListaIrregular.AddItem ("")
               ListaIrregular.AddItem (AC_Setor)
            End If
            '------------------------------------------------------------------------------------
            If AC_Grupo <> "GRUPO : " + TblCons("Grupo") + "-" + TblCons("GrupoNome") Then
               AC_Grupo = "GRUPO : " + TblCons("Grupo") + "-" + TblCons("GrupoNome")
               ListaIrregular.AddItem ("")
               ListaIrregular.AddItem (AC_Grupo)
               ListaIrregular.AddItem (String(Len(LblTitulo.Caption) + 10, "-"))
            End If
            '------------------------------------------------------------------------------------
            Ms = TblCons("Empresa") + " "
            Ms = Ms + TblCons("Produto") + " "
            Ms = Ms + MLeftSt(TblCons("Nome"), 40) + " "
            Ms = Ms + MFormat(TblCons("Data"), "##/##/####") + " "
            Ms = Ms + MFormat(TblCons("Final"), "9999999#,###") + " "
            Ms = Ms + Left(TblCons("Unidade") + Space(2), 2) + " "
            Ms = Ms + MFormat(TblCons("FinalCm"), "9999999#,####")
            If TblCons("Final") < 0 Then
               Ms = Ms + " NEGATIVO"
            End If
            If TblCons("Final") > 0 And TblCons("FinalCm") <= 0 Then
               Ms = Ms + " C.MÉDIO"
            End If
            
            If Ms <> "" Then ListaIrregular.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ListaIrregular.ListCount <> 0 Then
       CmdImpOK.Enabled = True
    End If
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arq = "C:\Linner\Video.Txt"
    Open Arq For Output As #1
    Print #1, String(Len(LblTitulo.Caption) + 10, "*")
    Emp = TblWorkEmp("Empresa") + "-" + TblWorkEmp("Fantasia")
    Print #1, Emp;
    Print #1, Space(Len(LblTitulo.Caption) + 10 - Len(Emp) - 10); Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    Print #1, String(Len(LblTitulo.Caption) + 10, "*")
    Print #1,
    Print #1, MCenterSt(UCase(Me.Caption) + "  ENTRE : " + TxtDatMin + " E " + TxtDatMax, Len(LblTitulo.Caption) + 10)
    Print #1,
    Print #1, Trim(LblTitulo.Caption)
    Print #1, String(Len(LblTitulo.Caption) + 10, "-")
    For A = 0 To ListaIrregular.ListCount - 1
        Print #1, ListaIrregular.List(A)
    Next A
    Print #1, String(Len(LblTitulo.Caption) + 10, "-")
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
