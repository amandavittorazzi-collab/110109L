VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelFinResumoCf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Resumo Contas Financeiras"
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
   Icon            =   "FrmRelFinResumoCf.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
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
         Picture         =   "FrmRelFinResumoCf.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelFinResumoCf.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelFinResumoCf.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5870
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
         Height          =   3630
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   210
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6403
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
            Height          =   2865
            Left            =   200
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   390
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4560
         TabIndex        =   3
         Top             =   240
         Width           =   6825
         _Version        =   65536
         _ExtentX        =   12039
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
            Index           =   21
            Left            =   5805
            Picture         =   "FrmRelFinResumoCf.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Classificar"
            Top             =   2880
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5805
            Picture         =   "FrmRelFinResumoCf.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   6
            ToolTipText     =   "Classificar"
            Top             =   255
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6465
            Picture         =   "FrmRelFinResumoCf.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   2880
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6135
            Picture         =   "FrmRelFinResumoCf.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   2880
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2460
            Index           =   2
            Left            =   150
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   10
            Top             =   3180
            Width           =   6615
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6465
            Picture         =   "FrmRelFinResumoCf.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   255
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6135
            Picture         =   "FrmRelFinResumoCf.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   255
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2220
            Index           =   1
            Left            =   120
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   5
            Top             =   600
            Width           =   6615
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelFinResumoCf.frx":4364
            Stretch         =   -1  'True
            Top             =   5700
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelFinResumoCf.frx":4C2E
            Stretch         =   -1  'True
            Top             =   5700
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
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
            Index           =   2
            Left            =   150
            TabIndex        =   9
            Top             =   2880
            Width           =   5700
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
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   5700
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
            Left            =   100
            TabIndex        =   14
            Top             =   5760
            Width           =   6615
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   90
         Top             =   4950
         Visible         =   0   'False
         Width           =   4395
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmRelFinResumoCf.frx":54F8
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraData 
         Height          =   555
         Left            =   90
         TabIndex        =   18
         Top             =   4110
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   979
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
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   20
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   19
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            Height          =   210
            Left            =   105
            TabIndex        =   22
            Top             =   195
            Width           =   420
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   21
            Top             =   195
            Width           =   120
         End
      End
   End
End
Attribute VB_Name = "FrmRelFinResumoCf"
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
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    TxtDataMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDataMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":                 LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "ContaFinanceira":         LstTam(LstMax) = 7
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    DoEvents
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'****************************************************************************************************************************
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
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
'************************************************** DATA *************************************************************************
'*********************************************************************************************************************************
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData.Text)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       MascTip = "##/##/####": MascCpo = TxtData.Text: Mascara: TxtData.Text = MascRet
       LimpaLista (0)
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If TxtData <> "" Then
         MascTip = "##/##/####": MascCpo = TxtData.Text: Mascara: TxtData.Text = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
    Termometro.Visible = False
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
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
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
    LimpaLista (Index)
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
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = True
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = False
            Next A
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
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Itens = Itens + 1
            End If
        Next A
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        If Itens > 999 Then
            CarregaSqlLdr (Index)
        End If
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaSqlLdr(ByVal Index As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp" + Chr(13)
    SQL = SQL + " (" + LstNom(Index) + "   VARCHAR2(" + CStr(LstTam(Index)) + "))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "Filtro" + LstNom(Index) + "Tmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Print #SqlLdrBuf, Trim(Right(Lista(Index).List(A), LstTam(Index)))
        End If
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + LstNom(Index) + " ON " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp (" + LstNom(Index) + ") COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Function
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
        SQL = " SELECT V.Codigo,V.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM  FinMovimento P,CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE P.Empresa = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Efetivar BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " GROUP BY  V.Codigo,V.Nome"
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
            MsgBox "Não há Codigo para este Filtro...", vbInformation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
      If Index = 2 Then
        SQL = " SELECT V.Codigo,V.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM  FinMovimento P,CadBancoCf V" + Chr(13)
        SQL = SQL + " WHERE P.Cf = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Efetivar BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY  V.Codigo,V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(Trim(TblCons("Codigo")) + "-" + TblCons("Nome") + Space(220), 220) + Trim(TblCons("Codigo")))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + Trim(TblCons("Codigo")) + Space(220), 220) + Trim(TblCons("Codigo")))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
   '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = 100
    Termometro.Value = 0
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinResumoCfRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".FinResumoCfRel AS" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS EMPRESA,CF,Sum(Debito) AS Debito,Sum(Credito) AS Credito" + Chr(13)
    SQL = SQL + " FROM ("
    SQL = SQL + "       SELECT CF,Decode(DC,'D',VALOR,0) AS Debito,Decode(DC,'C',VALOR,0) AS Credito" + Chr(13)
    SQL = SQL + "       FROM FinMovimento" + Chr(13)
    SQL = SQL + "       WHERE Efetivar BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + "       " + PLstSel("A", Lista(1), LstTam(1), "R", True, "Empresa") + Chr(13)
    SQL = SQL + "       " + PLstSel("A", Lista(2), LstTam(2), "R", True, "Cf") + Chr(13)
    SQL = SQL + "      )"
    SQL = SQL + " GROUP BY Cf"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 60
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CF ON " + UsuarioOracle + ".FinResumoCfRel (CF) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 70
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    Termometro.Value = 100
    '*************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
'*********************************************************************************************************************************
'************************************************** TIPO *************************************************************************
'*********************************************************************************************************************************
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub TxtEmiMin_GotFocus()
    TxtEmiMin.SelStart = 0
    TxtEmiMin.SelLength = Len(TxtEmiMin.Text)
End Sub
Private Sub TxtEmiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        LimpaLista (0)
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMin_LostFocus()
     TxtEmiMin = PFormat(TxtEmiMin, "##/##/####")
End Sub
Private Sub TxtEmiMax_GotFocus()
    TxtEmiMax.SelStart = 0
    TxtEmiMax.SelLength = Len(TxtEmiMax.Text)
End Sub
Private Sub TxtEmiMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        LimpaLista (0)
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMax_LostFocus()
    TxtEmiMax = PFormat(TxtEmiMax, "##/##/####")
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
