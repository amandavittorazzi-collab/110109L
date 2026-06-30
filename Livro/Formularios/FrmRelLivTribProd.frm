VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmRelLivTribProd 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Tributação de Icms por Produtos"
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
   Icon            =   "FrmRelLivTribProd.frx":0000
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
         Left            =   60
         Picture         =   "FrmRelLivTribProd.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   60
         Picture         =   "FrmRelLivTribProd.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelLivTribProd.frx":0B9E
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
         Height          =   4770
         Left            =   60
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   240
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   8414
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
            Height          =   4185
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
            Picture         =   "FrmRelLivTribProd.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Classificar"
            Top             =   2880
            Visible         =   0   'False
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5805
            Picture         =   "FrmRelLivTribProd.frx":1772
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
            Picture         =   "FrmRelLivTribProd.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   2880
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6135
            Picture         =   "FrmRelLivTribProd.frx":2906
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
            Picture         =   "FrmRelLivTribProd.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   255
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6135
            Picture         =   "FrmRelLivTribProd.frx":3A9A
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
            Picture         =   "FrmRelLivTribProd.frx":4364
            Stretch         =   -1  'True
            Top             =   5700
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelLivTribProd.frx":4C2E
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
            Width           =   6000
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
   End
End
Attribute VB_Name = "FrmRelLivTribProd"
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
'*********************************************************************************************************************************
Dim Titulo As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":      LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Data":         LstTam(LstMax) = 10
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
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
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivTribProdRelTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivTribProdRelTmp AS" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        G.Empresa," + Chr(13)
    SQL = SQL + "        G.Data" + Chr(13)
    SQL = SQL + " FROM EstGems G" + Chr(13)
    SQL = SQL + " WHERE G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = '1'" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        V.Empresa," + Chr(13)
    SQL = SQL + "        V.DataPedido AS Data" + Chr(13)
    SQL = SQL + " FROM VendaPedido V" + Chr(13)
    SQL = SQL + " WHERE V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   SUBSTR(V.Cfop,2) <> '929'" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        V.Empresa," + Chr(13)
    SQL = SQL + "        V.Data" + Chr(13)
    SQL = SQL + " FROM VendaEcf V" + Chr(13)
    SQL = SQL + " WHERE  V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + "T" + UsuarioCodigo + "_LivTribProdRelTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Data ON " + "T" + UsuarioCodigo + "_LivTribProdRelTmp (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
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
    LimpaLista (Index)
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
        SQL = " SELECT V.Codigo,V.Fantasia AS Nome " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivTribProdRelTmp P,CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE P.Empresa = V.Codigo" + Chr(13)
        SQL = SQL + " GROUP BY  V.Codigo,V.Fantasia"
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
            MsgBox "Não há Codigo para este Filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
      If Index = 2 Then
        SQL = "SELECT TO_CHAR(Data,'DD/MM/RRRR') AS Codigo,LPAD(Data - " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ",3,'0') AS Descricao" + Chr(13)
        SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivTribProdRelTmp" + Chr(13)
        SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "Empresa") + Chr(13)
        SQL = SQL + " GROUP BY Data"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    'Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Descricao") + Space(220), 220) + TblCons("Codigo"))
                     Lista(Index).AddItem (Left(TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                Else
                    'Lista(Index).AddItem (Left(Trim(TblCons("Codigo")) + "-" + TblCons("Descricao") + Space(220), 220) + TblCons("Codigo"))
                     Lista(Index).AddItem (Left(TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
    SQL = SQL + "  SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
    SQL = SQL + MSqlStr("PERÍODO : " + UCase(MOcor_Entre(Format(TblWorkEmp("Data"), "Long Date") + "]", "de ", "]"))) + " AS Periodo" + Chr(13)
    SQL = SQL + " FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivTribProdRelRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Movimento ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivTribProdRelRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM (" + Chr(13)
    SQL = SQL + "                SELECT DISTINCT" + Chr(13)
    SQL = SQL + "                       G.Empresa," + Chr(13)
    SQL = SQL + "                       I.Produto," + Chr(13)
    SQL = SQL + "                       P.Nome," + Chr(13)
    SQL = SQL + "                       C.UF," + Chr(13)
    SQL = SQL + "                       I.Cfop," + Chr(13)
    SQL = SQL + "                       I.Cst," + Chr(13)
    SQL = SQL + "                       I.Icms As Aliquota," + Chr(13)
    SQL = SQL + "                       I.Reducao As Reducao," + Chr(13)
    SQL = SQL + "                       ROUND(I.Icms*(100-I.Reducao)/100,2) AS AliquotaFinal," + Chr(13)
    SQL = SQL + "                       'ENTRADAS' AS Origem" + Chr(13)
    SQL = SQL + "                FROM EstGems G," + Chr(13)
    SQL = SQL + "                     EstGemsItem I," + Chr(13)
    SQL = SQL + "                     CadProduto P," + Chr(13)
    SQL = SQL + "                     CadFornecedor F," + Chr(13)
    SQL = SQL + "                     Cep C" + Chr(13)
    SQL = SQL + "                WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "                AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + "                AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(2), LstTam(2), "D", True, "G.Data") + Chr(13)
    SQL = SQL + "                AND   G.TipoGems = '1'" + Chr(13)
    SQL = SQL + "                AND   I.Cfop NOT IN ('0000','9999')" + Chr(13)
    SQL = SQL + "                UNION" + Chr(13)
    SQL = SQL + "                SELECT DISTINCT" + Chr(13)
    SQL = SQL + "                       V.Empresa," + Chr(13)
    SQL = SQL + "                       I.Produto," + Chr(13)
    SQL = SQL + "                       P.Nome," + Chr(13)
    SQL = SQL + "                       C.UF," + Chr(13)
    SQL = SQL + "                       I.Cfop," + Chr(13)
    SQL = SQL + "                       I.Cst," + Chr(13)
    SQL = SQL + "                       I.Icms As Aliquota," + Chr(13)
    SQL = SQL + "                       I.Reducao As Reducao," + Chr(13)
    SQL = SQL + "                       ROUND(I.Icms*(100-I.Reducao)/100,2) AS AliquotaFinal," + Chr(13)
    SQL = SQL + "                       'SAIDAS' AS Origem" + Chr(13)
    SQL = SQL + "                FROM VendaPedido V," + Chr(13)
    SQL = SQL + "                     VendaPedidoItem I," + Chr(13)
    SQL = SQL + "                     CadProduto P," + Chr(13)
    SQL = SQL + "                     CadDestinatario D," + Chr(13)
    SQL = SQL + "                     Cep C" + Chr(13)
    SQL = SQL + "                WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "                AND   V.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + "                AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(2), LstTam(2), "D", True, "V.DataPedido") + Chr(13)
    SQL = SQL + "                AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "                AND   SUBSTR(V.Cfop,2) <> '929'" + Chr(13)
    SQL = SQL + "                AND   I.Cfop NOT IN ('0000','9999')" + Chr(13)
    SQL = SQL + "                UNION" + Chr(13)
    SQL = SQL + "                SELECT DISTINCT" + Chr(13)
    SQL = SQL + "                       V.Empresa," + Chr(13)
    SQL = SQL + "                       I.Produto," + Chr(13)
    SQL = SQL + "                       P.Nome," + Chr(13)
    SQL = SQL + "                       C.UF," + Chr(13)
    SQL = SQL + "                       I.Cfop," + Chr(13)
    SQL = SQL + "                       I.Cst," + Chr(13)
    SQL = SQL + "                       I.Aliquota AS Aliquota," + Chr(13)
    SQL = SQL + "                       0 As Reducao," + Chr(13)
    SQL = SQL + "                       I.Aliquota AS AliquotaFinal," + Chr(13)
    SQL = SQL + "                       'SAIDAS PDV' AS Origem" + Chr(13)
    SQL = SQL + "                FROM VendaEcf V," + Chr(13)
    SQL = SQL + "                     VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + "                     CadProduto P," + Chr(13)
    SQL = SQL + "                     CadEmpresa E," + Chr(13)
    SQL = SQL + "                     Cep C" + Chr(13)
    SQL = SQL + "                WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "                AND   V.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + "                AND   E.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
    SQL = SQL + "                " + PLstSel("A", Lista(2), LstTam(2), "D", True, "V.Data") + Chr(13)
    SQL = SQL + "                AND   I.Cfop NOT IN ('0000','9999')" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '*************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
