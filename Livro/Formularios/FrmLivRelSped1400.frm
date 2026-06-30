VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelSped1400 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório do Registro 1400 - Dipam (Sped Fiscal)"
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
   Icon            =   "FrmLivRelSped1400.frx":0000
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
      Top             =   0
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
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmLivRelSped1400.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   120
         Picture         =   "FrmLivRelSped1400.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelSped1400.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   5880
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2190
         Top             =   5910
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
         Height          =   2700
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4762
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
            Height          =   2205
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4680
         TabIndex        =   4
         Top             =   180
         Width           =   6795
         _Version        =   65536
         _ExtentX        =   11994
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5760
            Picture         =   "FrmLivRelSped1400.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   7
            ToolTipText     =   "Classificar"
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6090
            Picture         =   "FrmLivRelSped1400.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6405
            Picture         =   "FrmLivRelSped1400.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   9
            ToolTipText     =   "Filtrar"
            Top             =   185
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   5100
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   6
            Top             =   525
            Width           =   6690
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   1
            Left            =   60
            TabIndex        =   5
            Top             =   180
            Width           =   5595
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelSped1400.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelSped1400.frx":31D0
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            Left            =   60
            TabIndex        =   10
            Top             =   5800
            Width           =   6700
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   525
         Left            =   90
         TabIndex        =   13
         Top             =   4140
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   926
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
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2790
            MaxLength       =   10
            TabIndex        =   15
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   870
            MaxLength       =   10
            TabIndex        =   14
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label LblData_A 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2490
            TabIndex        =   17
            Top             =   180
            Width           =   120
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
            Height          =   210
            Left            =   120
            TabIndex        =   16
            Top             =   180
            Width           =   630
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   420
         Left            =   90
         TabIndex        =   18
         Top             =   3630
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   741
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
         Begin Threed.SSOption OptOk 
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   19
            Top             =   150
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Entradas"
            ForeColor       =   32768
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptOk 
            Height          =   225
            Index           =   1
            Left            =   1560
            TabIndex        =   20
            Top             =   150
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Saídas"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptOk 
            Height          =   225
            Index           =   2
            Left            =   3390
            TabIndex        =   21
            Top             =   150
            Width           =   705
            _Version        =   65536
            _ExtentX        =   1235
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            ForeColor       =   8388608
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
            Font3D          =   1
         End
      End
   End
End
Attribute VB_Name = "FrmLivRelSped1400"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'*********************************************************************************************************************************
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":          LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = TblWorkEmp("Data")
    '****************************************************************************************************************************
    TxtDataIni.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Print #1, Left("Detalhamento R1400" + Space(40), 40) + "LivSped1400.Rpt"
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
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptOk_Click(Index As Integer, Value As Integer)
    LimpaLista (0)
    CmdFiltro.SetFocus
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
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
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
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
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '*****************************************************************************************************************************
    GeraTabAux
    '*****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 0).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False: CmdLista(A * 10 + 2).Picture = ImgLista(0).Picture
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 0).ToolTipText = "Buscar"
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
    CmdImpOK.Enabled = False
End Function
Private Sub Lista_DblClick(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    If LstIndex < 0 Then Exit Sub
    LstTop = Lista(Index).TopIndex
    If Lista(Index).Selected(LstIndex) = True Then
        Lista(Index).Selected(LstIndex) = False
    Else
        Lista(Index).Selected(LstIndex) = True
    End If
    Lista(Index).TopIndex = LstTop
End Sub
Private Sub Lista_Click(Index As Integer)
    If LstClick = True Then Exit Sub
    Dim ALoop As Integer
    '****************************************************************************************************************************
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    LimpaLista (Index)
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoop = Index + 1 To LstMax
        Lista(ALoop).Clear
        LblLista(ALoop).BackColor = &H8000000F
        CmdLista(ALoop * 10 + 0).Enabled = False
        CmdLista(ALoop * 10 + 1).Enabled = False
        CmdLista(ALoop * 10 + 2).Enabled = False
        CmdLista(ALoop * 10 + 3).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
End Sub
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    Dim Ok As Boolean
    Ok = False
    ListaClick = True
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Ok = True
            Exit For
        End If
    Next A
    If Ok = True Then
        CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
    Else
        CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
    End If
    If CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture Then
        CmdLista(Index * 10 + 2).ToolTipText = "Todos"
        CmdLista(Index * 10 + 3).Enabled = False
    Else
        CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
        CmdLista(Index * 10 + 3).Enabled = True
    End If
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 1 Then
        If ListaClass(Index) = False Then
            ListaClass(Index) = True
        Else
            ListaClass(Index) = False
        End If
        CarregaLista (Index)
        Exit Sub
    End If
    If CmdIndex = 2 Then
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For ALoop = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(ALoop) = True
            Next ALoop
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For ALoop = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(ALoop) = False
            Next ALoop
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
            CmdLista(Index * 10 + 2).ToolTipText = "Todos"
            CmdLista(Index * 10 + 3).Enabled = False
        End If
        Lista(Index).Visible = True
        DoEvents
        Exit Sub
    End If
    If CmdIndex = 3 Then
        Dim Itens As Integer
        Itens = 0
        For ALoop = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(ALoop) = True Then
                Itens = Itens + 1
            End If
        Next ALoop
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadEmpresa E," + Chr(13)
        SQL = SQL + "T" + UsuarioCodigo + "_LivRelSped1400Tmp T"
        SQL = SQL + " WHERE E.Codigo = T.Empresa" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " E.Codigo,E.Nome" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 0).Enabled = True
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Private Sub GeraTabAux()
    '*****************************************************************************************************************************
    Dim CodMunicipioBahia                                                           As String
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If EmpresaUF = "BA" And CDate(TxtDataMin) < CDate("01/01/2018") Then Exit Sub
    '*****************************************************************************************************************************
    If EmpresaUF = "BA" Then
        '*************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " M.Codigo" + Chr(13)
        SQL = SQL + " FROM CadMunicipio M," + Chr(13)
        SQL = SQL + "      Cep C," + Chr(13)
        SQL = SQL + "      CadEmpresa E" + Chr(13)
        SQL = SQL + " WHERE E.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Nome = C.Nome" + Chr(13)
        SQL = SQL + " AND   M.UF = C.UF" + Chr(13)
        SQL = SQL + " AND   E.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsMun = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsMun.EOF) Then
            CodMunicipioBahia = Replace(TblConsMun("Codigo"), "-", "")
        End If
        Set TblConsMun = Nothing
    End If
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelSped1400Tmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelSped1400Tmp AS" + Chr(13)
    '*****************************************************************************************************************************
    If EmpresaUF <> "BA" Then
        If OptOk(0).Value = True Or OptOk(2).Value = True Then
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Tipo," + Chr(13)
            SQL = SQL + " Data," + Chr(13)
            SQL = SQL + " Documento," + Chr(13)
            SQL = SQL + " ParticipanteCodigo," + Chr(13)
            SQL = SQL + " ParticipanteNome," + Chr(13)
            SQL = SQL + " ParticipanteCnpjCpf," + Chr(13)
            SQL = SQL + " Cfop," + Chr(13)
            SQL = SQL + " Referencia  AS ProdutoCodigo," + Chr(13)
            SQL = SQL + " ProdutoNome," + Chr(13)
            SQL = SQL + " Municipio," + Chr(13)
            SQL = SQL + " Codigo," + Chr(13)
            SQL = SQL + " Produto," + Chr(13)
            SQL = SQL + " Total" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + "       G.Empresa," + Chr(13)
            SQL = SQL + "       G.Registro," + Chr(13)
            SQL = SQL + "       'ENTRADA' AS Tipo," + Chr(13)
            SQL = SQL + "       G.Data," + Chr(13)
            SQL = SQL + "       G.Documento," + Chr(13)
            SQL = SQL + "       G.DocumentoEmitente AS ParticipanteCodigo," + Chr(13)
            SQL = SQL + "       F.Razao AS ParticipanteNome," + Chr(13)
            SQL = SQL + "       F.CnpjCpf AS ParticipanteCnpjCpf," + Chr(13)
            SQL = SQL + "       I.Cfop," + Chr(13)
            SQL = SQL + "       I.Produto AS ProdutoCodigo," + Chr(13)
            SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
            SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
            SQL = SQL + "       REPLACE(M.Codigo,'-','')AS Codigo," + Chr(13)
            SQL = SQL + "       M.Codigo AS Municipio," + Chr(13)
            If EmpresaUF = "SP" Or EmpresaUF = "MG" Or EmpresaUF = "ES" Or EmpresaUF = "RS" Or (EmpresaUF = "RJ" And CDate(TxtDataMin) >= CDate("01/01/2019")) Then
                If EmpresaUF = "SP" Then SQL = SQL + "       'SPDIPAM11' AS Produto," + Chr(13)
                If EmpresaUF = "MG" Then SQL = SQL + "       'Produtos_Agropecuarios' AS Produto," + Chr(13)
                If EmpresaUF = "ES" Then SQL = SQL + "       'ESIPM02' AS Produto," + Chr(13)
                If EmpresaUF = "RS" Then SQL = SQL + "       '05' AS Produto," + Chr(13)
                If EmpresaUF = "RJ" Then SQL = SQL + "       'RJVAF20002' AS Produto," + Chr(13)
            Else
                SQL = SQL + "       P.Referencia AS Produto," + Chr(13)
            End If
            SQL = SQL + "       I.Total AS Total" + Chr(13)
            SQL = SQL + "       FROM " + Chr(13)
            SQL = SQL + "       Estgems G," + Chr(13)
            SQL = SQL + "       EstgemsItem I," + Chr(13)
            SQL = SQL + "       CadProduto P," + Chr(13)
            SQL = SQL + "       CadTipoMovimento T," + Chr(13)
            SQL = SQL + "       CadFornecedor F," + Chr(13)
            SQL = SQL + "       Cep C," + Chr(13)
            SQL = SQL + "       CadMunicipio M" + Chr(13)
            SQL = SQL + "       WHERE G.Registro = I.Registro" + Chr(13)
            SQL = SQL + "       AND   I.Produto = P.Codigo" + Chr(13)
            SQL = SQL + "       AND   G.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + "       AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + "       AND   F.Cep = C.Codigo" + Chr(13)
            SQL = SQL + "       AND   C.Nome = M.Nome" + Chr(13)
            SQL = SQL + "       AND   C.Uf = M.Uf" + Chr(13)
            SQL = SQL + "       AND   G.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "       AND   G.RegFiscal IS NOT NULL" + Chr(13)
            SQL = SQL + "       AND   G.Documento IS NOT NULL" + Chr(13)
            SQL = SQL + "       AND   G.DocumentoEspecie NOT IN('CE','CT')" + Chr(13)
            SQL = SQL + "       AND   G.TipoGems = '1'" + Chr(13)
            SQL = SQL + "       AND   T.LivrosIcms = 'X'" + Chr(13)
            SQL = SQL + "       AND   I.Total <> 0" + Chr(13)
            SQL = SQL + "       AND   F.Tipo = '11'" + Chr(13)                '                                                                       'Produtor Rural
            SQL = SQL + "       AND   C.UF = " + MSqlStr(EmpresaUF) + Chr(13) '                                                                       'Somente Do Estado
            SQL = SQL + "      )" + Chr(13)
        End If
    Else
        If OptOk(0).Value = True Or OptOk(2).Value = True Then
            SQL = SQL + "  SELECT" + Chr(13)
            SQL = SQL + "       E.Empresa," + Chr(13)
            SQL = SQL + "       E.Registro," + Chr(13)
            SQL = SQL + "       'ENTRADA' AS Tipo," + Chr(13)
            SQL = SQL + "       E.Data," + Chr(13)
            SQL = SQL + "       E.Documento," + Chr(13)
            SQL = SQL + "       E.DocumentoEmitente AS ParticipanteCodigo," + Chr(13)
            SQL = SQL + "       Cf.Razao AS ParticipanteNome," + Chr(13)
            SQL = SQL + "       Cf.CnpjCpf AS ParticipanteCnpjCpf," + Chr(13)
            SQL = SQL + "       Ei.Cfop," + Chr(13)
            SQL = SQL + "       P.Referencia AS ProdutoCodigo," + Chr(13)
            SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
            SQL = SQL + "         CASE" + Chr(13)
            SQL = SQL + "              WHEN Ei.Cfop IN('2949','3949') THEN" + Chr(13)
            SQL = SQL + "                  Cmemp.Codigo" + Chr(13)
            SQL = SQL + "              ELSE" + Chr(13)
            SQL = SQL + "                  CmForn.Codigo" + Chr(13)
            SQL = SQL + "        END AS Municipio," + Chr(13)
            SQL = SQL + "         CASE" + Chr(13)
            SQL = SQL + "              WHEN Ei.Cfop IN('2949','3949') THEN" + Chr(13)
            SQL = SQL + "                  REPLACE(Cmemp.Codigo, '-', '')" + Chr(13)
            SQL = SQL + "              ELSE" + Chr(13)
            SQL = SQL + "                  REPLACE(CmForn.Codigo, '-', '')" + Chr(13)
            SQL = SQL + "        END AS Codigo" + Chr(13)
            SQL = SQL + "              ,'BAE06' AS Produto," + Chr(13)
            SQL = SQL + "              Ei.Total AS Total" + Chr(13)
            SQL = SQL + "        FROM  EstGemsItem Ei," + Chr(13)
            SQL = SQL + "              EstGems E," + Chr(13)
            SQL = SQL + "              CadProduto P," + Chr(13)
            SQL = SQL + "              CadFornecedor Cf," + Chr(13)
            SQL = SQL + "              CadEmpresa Ce," + Chr(13)
            SQL = SQL + "              Cep CepForn," + Chr(13)
            SQL = SQL + "              Cep CepEmp," + Chr(13)
            SQL = SQL + "              CadMunicipio CmForn," + Chr(13)
            SQL = SQL + "              CadMunicipio Cmemp" + Chr(13)
            SQL = SQL + "       WHERE  Ei.Registro = E.Registro" + Chr(13)
            SQL = SQL + "         AND  Ei.Produto = P.Codigo" + Chr(13)
            SQL = SQL + "         AND  E.DocumentoEmitente = Cf.Codigo" + Chr(13)
            SQL = SQL + "         AND  Ce.Codigo = E.Empresa" + Chr(13)
            SQL = SQL + "         AND  CepForn.Codigo = Cf.Cep" + Chr(13)
            SQL = SQL + "         AND  CepEmp.Codigo = Ce.Cep" + Chr(13)
            SQL = SQL + "         AND  CmForn.Nome = CepForn.Nome" + Chr(13)
            SQL = SQL + "         AND  CmForn.UF = CepForn.UF" + Chr(13)
            SQL = SQL + "         AND  CmEmp.Nome = CepEmp.Nome" + Chr(13)
            SQL = SQL + "         AND  CmEmp.UF = CepEmp.UF" + Chr(13)
            SQL = SQL + "         AND  E.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "         AND  E.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivroSIcms = 'X')" + Chr(13)
            SQL = SQL + "         AND  SUBSTR(Ei.Cfop,2,3)= '949'" + Chr(13)
            SQL = SQL + "         AND  E.DocumentoEspecie NOT IN('CE','CT')" + Chr(13)
            '----------------------------------------------------------------------------------------------------------------
            SQL = SQL + "       UNION ALL" + Chr(13)
            '----------------------------------------------------------------------------------------------------------------
            SQL = SQL + "       SELECT" + Chr(13)
            SQL = SQL + "       E.Empresa," + Chr(13)
            SQL = SQL + "       E.Registro," + Chr(13)
            SQL = SQL + "       'ENTRADA' AS Tipo," + Chr(13)
            SQL = SQL + "       E.Data," + Chr(13)
            SQL = SQL + "       E.Documento," + Chr(13)
            SQL = SQL + "       E.DocumentoEmitente AS ParticipanteCodigo," + Chr(13)
            SQL = SQL + "       Cf.Razao AS ParticipanteNome," + Chr(13)
            SQL = SQL + "       Cf.CnpjCpf AS ParticipanteCnpjCpf," + Chr(13)
            SQL = SQL + "       Ei.Cfop," + Chr(13)
            SQL = SQL + "       P.Referencia AS ProdutoCodigo," + Chr(13)
            SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
            SQL = SQL + "       CASE" + Chr(13)
            SQL = SQL + "                WHEN SUBSTR(Ei.Cfop, 1, 1) = '2' THEN" + Chr(13)
            SQL = SQL + "                  CmEmp.Codigo" + Chr(13)
            SQL = SQL + "                ELSE" + Chr(13)
            SQL = SQL + "                  CmForn.Codigo" + Chr(13)
            SQL = SQL + "       END AS Municipio," + Chr(13)
            SQL = SQL + "       CASE" + Chr(13)
            SQL = SQL + "                WHEN SUBSTR(Ei.Cfop, 1, 1) = '2' THEN" + Chr(13)
            SQL = SQL + "                  REPLACE(CmEmp.Codigo, '-', '')" + Chr(13)
            SQL = SQL + "                ELSE" + Chr(13)
            SQL = SQL + "                  REPLACE(CmForn.Codigo, '-', '')" + Chr(13)
            SQL = SQL + "       END AS Codigo," + Chr(13)
            SQL = SQL + "       'BAE05' AS Produto," + Chr(13)
            SQL = SQL + "        NVL(Ei.ValorIcmsSt,0)+NVL(Ei.FecpSt,0)+NVL(Ei.Ipi,0) AS TOTAL" + Chr(13)
            SQL = SQL + "        FROM  EstGemsItem Ei," + Chr(13)
            SQL = SQL + "              EstGems E," + Chr(13)
            SQL = SQL + "              CadProduto P," + Chr(13)
            SQL = SQL + "              CadFornecedor Cf," + Chr(13)
            SQL = SQL + "              CadEmpresa Ce," + Chr(13)
            SQL = SQL + "              Cep CepForn," + Chr(13)
            SQL = SQL + "              Cep CepEmp," + Chr(13)
            SQL = SQL + "              CadMunicipio CmForn," + Chr(13)
            SQL = SQL + "              CadMunicipio CmEmp" + Chr(13)
            SQL = SQL + "       WHERE  Ei.Registro = E.Registro" + Chr(13)
            SQL = SQL + "         AND  Ei.Produto = P.Codigo" + Chr(13)
            SQL = SQL + "         AND  E.DocumentoEmitente = Cf.Codigo" + Chr(13)
            SQL = SQL + "         AND  Ce.Codigo = E.Empresa" + Chr(13)
            SQL = SQL + "         AND  CepForn.Codigo = Cf.Cep" + Chr(13)
            SQL = SQL + "         AND  CepEmp.Codigo = Ce.Cep" + Chr(13)
            SQL = SQL + "         AND  CmForn.Nome = CepForn.Nome" + Chr(13)
            SQL = SQL + "         AND  CmForn.UF = CepForn.UF" + Chr(13)
            SQL = SQL + "         AND  CmEmp.Nome = CepEmp.Nome" + Chr(13)
            SQL = SQL + "         AND  CmEmp.UF = CepEmp.UF" + Chr(13)
            SQL = SQL + "         AND  E.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "         AND  E.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivroSIcms = 'X')" + Chr(13)
            SQL = SQL + "         AND  SUBSTR(Ei.Cfop,1,1) in ('1', '2')" + Chr(13)
            SQL = SQL + "         AND  (NVL(Ei.ValorIcmsSt,0)+ NVL(Ei.FecpSt,0)+ NVL(Ei.Ipi,0))> 0" + Chr(13)
            SQL = SQL + "         AND  E.DocumentoEspecie NOT IN('CE','CT')" + Chr(13)
        End If
        If OptOk(2).Value = True Then
           '----------------------------------------------------------------------------------------------------------------
           SQL = SQL + "       UNION ALL" + Chr(13)
           '----------------------------------------------------------------------------------------------------------------
        End If
        If OptOk(1).Value = True Or OptOk(2).Value = True Then
            SQL = SQL + "       SELECT" + Chr(13)
            SQL = SQL + "       V.Empresa," + Chr(13)
            SQL = SQL + "       V.Registro," + Chr(13)
            SQL = SQL + "       'SAIDA' AS Tipo," + Chr(13)
            SQL = SQL + "       V.DataPedido AS Data," + Chr(13)
            SQL = SQL + "       V.Nota AS Documento," + Chr(13)
            SQL = SQL + "       V.Destinatario AS ParticipanteCodigo," + Chr(13)
            SQL = SQL + "       D.NomeFat AS ParticipanteNome," + Chr(13)
            SQL = SQL + "       D.CnpjCpf AS ParticipanteCnpjCpf," + Chr(13)
            SQL = SQL + "       I.Cfop," + Chr(13)
            SQL = SQL + "       P.Referencia AS ProdutoCodigo," + Chr(13)
            SQL = SQL + "       P.Nome AS ProdutoNome," + Chr(13)
            SQL = SQL + "       M.Codigo AS Municipio," + Chr(13)
            SQL = SQL + "       REPLACE (M.Codigo,'-','') AS Codigo," + Chr(13)
            SQL = SQL + "       'BAS06' AS PRODUTO," + Chr(13)
            SQL = SQL + "       I.Total AS Total" + Chr(13)
            SQL = SQL + "       FROM   VendaPedido      V," + Chr(13)
            SQL = SQL + "              VendaPedidoItem  I," + Chr(13)
            SQL = SQL + "              CadProduto P," + Chr(13)
            SQL = SQL + "              CadTipoMovimento T," + Chr(13)
            SQL = SQL + "              CadDestinatario  D," + Chr(13)
            SQL = SQL + "              Cep              C," + Chr(13)
            SQL = SQL + "              CadMunicipio     M" + Chr(13)
            SQL = SQL + "        WHERE  V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "          AND  I.Produto = P.Codigo" + Chr(13)
            SQL = SQL + "          AND  V.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + "          AND  V.Destinatario = D.Codigo" + Chr(13)
            SQL = SQL + "          AND  D.Cep = C.Codigo" + Chr(13)
            SQL = SQL + "          AND  C.Nome = M.Nome" + Chr(13)
            SQL = SQL + "          AND  C.Uf = M.Uf" + Chr(13)
            SQL = SQL + "          AND  V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND   " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "          AND   V.RegFiscal IS NOT NULL" + Chr(13)
            SQL = SQL + "          AND   V.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + "          AND   I.Cfop = '5949'" + Chr(13)
            SQL = SQL + "          AND   V.EntSai = 'S'" + Chr(13)
            SQL = SQL + "          AND   T.LivrosIcms = 'X'" + Chr(13)
            SQL = SQL + "          AND   I.Total<>0" + Chr(13)
        End If
    End If
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Periodo       VARCHAR2(50)," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(50)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptOk(0).Value = True Then Tipo = OptOk(0).Caption
    If OptOk(1).Value = True Then Tipo = OptOk(1).Caption
    If OptOk(2).Value = True Then Tipo = OptOk(2).Caption
    '****************************************************************************************************************************
    For A = 0 To Lista(1).ListCount - 1
        If Lista(1).Selected(A) = True Then
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
            SQL = SQL + " (Empresa,Periodo,Observacao,Filtro)" + Chr(13)
            SQL = SQL + " VALUES ("
            SQL = SQL + " " + MSqlStr(Right(Lista(1).List(A), LstTam(1))) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr("PERÍODO : " + TxtDataMin + " A " + TxtDataMax) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr("FILTRO (ECF/PEDIDO) : " + UCase(Tipo)) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr("EMPRESAS : " + Left(PLstSel("T", Lista(1), LstTam(1), "R", True), 2048)) + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
     Next A
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivRelSped1400Rel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelSped1400Rel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivRelSped1400Tmp "
    SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivRelSped1400Rel_Reg ON " + "T" + UsuarioCodigo + "_LivRelSped1400Rel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivRelSped1400Rel_Dat ON " + "T" + UsuarioCodigo + "_LivRelSped1400Rel (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivRelSped1400Rel_Emp ON " + "T" + UsuarioCodigo + "_LivRelSped1400Rel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivRelSped1400Rel_Tip ON " + "T" + UsuarioCodigo + "_LivRelSped1400Rel (Tipo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


