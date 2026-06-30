VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmRelLivPisCofins1050 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório do Registro 1050-Detalhamento de Ajustes de Base de Cálculo – Valores Extra Apuração na EFD Contribuições"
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
   Icon            =   "FrmRelLivPisCofins1050.frx":0000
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
         Picture         =   "FrmRelLivPisCofins1050.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   120
         Picture         =   "FrmRelLivPisCofins1050.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelLivPisCofins1050.frx":0B9E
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
            Picture         =   "FrmRelLivPisCofins1050.frx":0EA8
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
            Picture         =   "FrmRelLivPisCofins1050.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6405
            Picture         =   "FrmRelLivPisCofins1050.frx":203C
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
            Picture         =   "FrmRelLivPisCofins1050.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelLivPisCofins1050.frx":31D0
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
            Caption         =   "VendaEcf"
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
            Caption         =   "VendaPedido"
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
Attribute VB_Name = "FrmRelLivPisCofins1050"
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
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Print #1, Left("Detalhamento R1050-Analítico" + Space(40), 40) + "LivPisCofins1050.Rpt"
        Print #1, Left("Detalhamento R1050-Data" + Space(40), 40) + "LivPisCofins1050Dt.Rpt"
        Print #1, Left("Detalhamento R1050-Data/Tipo" + Space(40), 40) + "LivPisCofins1050DtTp.Rpt"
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
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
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
        SQL = SQL + " Codigo AS Codigo," + Chr(13)
        SQL = SQL + " Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadEmpresa" + Chr(13)
        If OptOk(0).Value = True Then
            SQL = SQL + " WHERE Codigo IN(SELECT Empresa" + Chr(13)
            SQL = SQL + "                 FROM VendaEcf " + Chr(13)
            SQL = SQL + "                 WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "                )" + Chr(13)
        End If
        If OptOk(1).Value = True Then
            SQL = SQL + " WHERE Codigo IN(SELECT Empresa" + Chr(13)
            SQL = SQL + "                 FROM VendaPedido " + Chr(13)
            SQL = SQL + "                 WHERE DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "                 AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            SQL = SQL + "                 AND   EntSai = 'S'" + Chr(13)
            SQL = SQL + "                 AND   Nota IS NOT NULL" + Chr(13)
            If IntegracaoTerceiros = False Then
                SQL = SQL + "                 AND   Protocolo IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + "                )" + Chr(13)
        End If
        If OptOk(2).Value = True Then
            SQL = SQL + " WHERE Codigo IN(SELECT Empresa" + Chr(13)
            SQL = SQL + "                 FROM VendaEcf " + Chr(13)
            SQL = SQL + "                 WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + "                )" + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Codigo,Nome" + Chr(13)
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
Private Sub CmdImpCancel_Click()
    Unload Me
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
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel " + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Data          DATE         ," + Chr(13)
    SQL = SQL + " Tipo          VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " Registro      VARCHAR2(20) ," + Chr(13)
    SQL = SQL + " Documento     VARCHAR2(20) ," + Chr(13)
    SQL = SQL + " Produto       VARCHAR2(7) ," + Chr(13)
    SQL = SQL + " ValorIcms     NUMBER(16,4) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel" + Chr(13)
    If OptOk(0).Value = True Or OptOk(2).Value = True Then
            SQL = SQL + " SELECT V.Empresa," + Chr(13)
            SQL = SQL + "        V.Data AS Data," + Chr(13)
            SQL = SQL + "        'ECF' AS Tipo," + Chr(13)
            SQL = SQL + "        V.Registro," + Chr(13)
            SQL = SQL + "        'ECF-'||V.ECF AS Documento," + Chr(13)
            SQL = SQL + "        I.Produto," + Chr(13)
            SQL = SQL + "        SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + " FROM VendaEcf V," + Chr(13)
            SQL = SQL + "      VendaEcfCupom C," + Chr(13)
            SQL = SQL + "      VendaEcfCupomItem I" + Chr(13)
            SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   V.Registro = C.Registro" + Chr(13)
            SQL = SQL + " AND   I.Cupom = C.Cupom" + Chr(13)
            SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
            SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
            SQL = SQL + " AND   C.Situacao='00'" + Chr(13)
            SQL = SQL + " AND   I.ValorIcms<>0" + Chr(13)
            SQL = SQL + " AND   I.Pis=0" + Chr(13)
            SQL = SQL + " AND   I.CstPis<>'01'" + Chr(13)
            SQL = SQL + " GROUP BY  V.Empresa," + Chr(13)
            SQL = SQL + "           V.Data," + Chr(13)
            SQL = SQL + "           V.Registro," + Chr(13)
            SQL = SQL + "           'ECF-'||V.ECF," + Chr(13)
            SQL = SQL + "           I.Produto" + Chr(13)
    End If
    If OptOk(2).Value = True Then
       SQL = SQL + " UNION" + Chr(13)
    End If
    If OptOk(1).Value = True Or OptOk(2).Value = True Then
            SQL = SQL + " SELECT P.Empresa," + Chr(13)
            SQL = SQL + "        P.DataPedido AS Data," + Chr(13)
            SQL = SQL + "        'PED' AS Tipo," + Chr(13)
            SQL = SQL + "        P.Registro," + Chr(13)
            SQL = SQL + "        P.Nota AS Documento," + Chr(13)
            SQL = SQL + "        I.Produto," + Chr(13)
            SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + " FROM   VendaPedido P," + Chr(13)
            SQL = SQL + "        VendaPedidoItem I" + Chr(13)
            SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   P.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa") + Chr(13)
            SQL = SQL + " AND   P.EntSai='S'" + Chr(13)
            SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
            SQL = SQL + " AND   P.Cfop IN (SELECT Codigo FROM   LivCfop WHERE  Servico IS NULL)" + Chr(13)
            SQL = SQL + " AND   SUBSTR(P.Cfop,2,3) NOT IN ('605','602')" + Chr(13)
            SQL = SQL + " AND   P.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   P.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   P.SituacaoDocFiscal NOT IN ('02','04')" + Chr(13)
            SQL = SQL + " AND   I.ValorIcms<>0" + Chr(13)
            SQL = SQL + " AND   I.Pis=0" + Chr(13)
            SQL = SQL + " AND   I.CstPis<>'01'" + Chr(13)
            SQL = SQL + " GROUP BY  P.Empresa," + Chr(13)
            SQL = SQL + "           P.DataPedido," + Chr(13)
            SQL = SQL + "           P.Registro," + Chr(13)
            SQL = SQL + "           P.Nota," + Chr(13)
            SQL = SQL + "           I.Produto" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsR1050Rel_Reg ON " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsR1050Rel_Dat ON " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsR1050Rel_Emp ON " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsR1050Rel_Tip ON " + "T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel (Tipo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivPisCofins1050.rpt") Then
        '************************************************************************************************************************
        Sql_LivPisCofins1050
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivPisCofins1050Dt.rpt") Then
        '************************************************************************************************************************
        Sql_LivPisCofins1050Dt
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivPisCofins1050DtTp.rpt") Then
        '************************************************************************************************************************
        Sql_LivPisCofins1050DtTp
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivPisCofins1050()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Data," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Tipo," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Registro," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Documento," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Produto," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.ValorIcms," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Observacao," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel SpedPisCofinsR1050Rel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE SpedPisCofinsR1050Rel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Data ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Tipo ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Registro ASC," + Chr(13)
    SQL = SQL + "     CadProduto.Nome ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivPisCofins1050Dt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.Data," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.Tipo," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.Registro," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.Documento," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.Produto," + Chr(13)
    SQL = SQL + "         SpedPisCofinsR1050Rel.ValorIcms," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Observacao," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "         WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "         CadProduto.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf                   " + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel SpedPisCofinsR1050Rel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE SpedPisCofinsR1050Rel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Data ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Tipo ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Registro ASC," + Chr(13)
    SQL = SQL + "     CadProduto.Nome ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivPisCofins1050DtTp()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Data," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Tipo," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Registro," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Documento," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Produto," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.ValorIcms," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Observacao," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_SpedPisCofinsR1050Rel SpedPisCofinsR1050Rel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE SpedPisCofinsR1050Rel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsR1050Rel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Empresa ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Data ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Tipo ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsR1050Rel.Registro ASC," + Chr(13)
    SQL = SQL + "     CadProduto.Nome ASC" + Chr(13)
End Sub
'********************************************************************************************************************************Private Sub Form_Unload(Cancel As Integer)
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


