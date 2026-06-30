VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelStFem 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Valores de Base de Cálculo/Imposto de St, Fem e  Dedução"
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
   Icon            =   "FrmLivRelStFem.frx":0000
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
      Begin VB.Frame FraData 
         Height          =   996
         Left            =   60
         TabIndex        =   3
         Top             =   4050
         Width           =   4400
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3030
            MaxLength       =   10
            TabIndex        =   7
            Top             =   400
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   5
            Top             =   400
            Width           =   1100
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2500
            TabIndex        =   6
            Top             =   400
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   100
            TabIndex        =   4
            Top             =   400
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   60
         Picture         =   "FrmLivRelStFem.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   60
         Picture         =   "FrmLivRelStFem.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelStFem.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   21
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
         Height          =   3570
         Left            =   60
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   240
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6297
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
            Height          =   3030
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
         TabIndex        =   8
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
            Picture         =   "FrmLivRelStFem.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   2880
            Visible         =   0   'False
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5805
            Picture         =   "FrmLivRelStFem.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Classificar"
            Top             =   255
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6465
            Picture         =   "FrmLivRelStFem.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   2880
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6135
            Picture         =   "FrmLivRelStFem.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   17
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
            TabIndex        =   15
            Top             =   3180
            Width           =   6615
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6465
            Picture         =   "FrmLivRelStFem.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   255
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6135
            Picture         =   "FrmLivRelStFem.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   12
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
            TabIndex        =   10
            Top             =   600
            Width           =   6615
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelStFem.frx":4364
            Stretch         =   -1  'True
            Top             =   5700
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelStFem.frx":4C2E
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
            TabIndex        =   14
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
            TabIndex        =   9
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
            TabIndex        =   19
            Top             =   5760
            Width           =   6615
         End
      End
   End
End
Attribute VB_Name = "FrmLivRelStFem"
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
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":      LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Tipo":         LstTam(LstMax) = 10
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
        Print #1, MLeftSt("Valores de Base de Cálculo", 40) + "LivRelStFem.rpt"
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
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivStFemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivStFemTmp AS" + Chr(13)
    SQL = SQL + " SELECT 'SAIDA' AS Tipo," + Chr(13)
    SQL = SQL + "        V.Empresa," + Chr(13)
    SQL = SQL + "        V.DataPedido AS Data," + Chr(13)
    SQL = SQL + "        V.Nota AS Documento," + Chr(13)
    SQL = SQL + "        SUM(I.BaseIcmsSt) AS BaseSt," + Chr(13)
    SQL = SQL + "        SUM(I.ValorIcmsSt) AS ValorSt," + Chr(13)
    SQL = SQL + "        SUM(I.BaseIcmsSt) * 2 / 100 AS Fem," + Chr(13)
    SQL = SQL + "        SUM(I.ValorIcmsSt - (I.BaseIcmsSt) * 2 / 100) AS ValorStDeduzido" + Chr(13)
    SQL = SQL + " FROM VendaPedidoItem I," + Chr(13)
    SQL = SQL + "      VendaPedido V" + Chr(13)
    SQL = SQL + " WHERE I.Registro = V.Registro" + Chr(13)
    SQL = SQL + " AND   V.DataPedido  " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo" + Chr(13)
    SQL = SQL + "                            FROM CadTipoMovimento" + Chr(13)
    SQL = SQL + "                            WHERE LivrosIcms = 'X'" + Chr(13)
    SQL = SQL + "                          )" + Chr(13)
    SQL = SQL + " AND   I.BaseIcmsSt > 0" + Chr(13)
    SQL = SQL + " AND   I.ValorIcmsSt > 0" + Chr(13)
    SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
    SQL = SQL + "          V.DataPedido," + Chr(13)
    SQL = SQL + "          V.Nota" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT 'ENTRADA' AS Tipo," + Chr(13)
    SQL = SQL + "        G.Empresa," + Chr(13)
    SQL = SQL + "        G.Data AS Data," + Chr(13)
    SQL = SQL + "        G.Documento AS Nota," + Chr(13)
    SQL = SQL + "        SUM(I.BaseSt) AS BaseSt," + Chr(13)
    SQL = SQL + "        SUM(I.ValorIcmsSt) AS ValorSt," + Chr(13)
    SQL = SQL + "        SUM(I.Fecp) AS Fem," + Chr(13)
    SQL = SQL + "        SUM(I.ValorIcmsSt - I.Fecp) AS ValorStDeduzido" + Chr(13)
    SQL = SQL + " FROM EstGemsItem I," + Chr(13)
    SQL = SQL + "      EstGems G" + Chr(13)
    SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
    SQL = SQL + " AND   G.Data  " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = '1'" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo" + Chr(13)
    SQL = SQL + "                            FROM CadTipoMovimento" + Chr(13)
    SQL = SQL + "                            WHERE LivrosIcms = 'X'" + Chr(13)
    SQL = SQL + "                          )" + Chr(13)
    SQL = SQL + " AND   I.BaseSt > 0" + Chr(13)
    SQL = SQL + " AND   I.ValorIcmsSt > 0" + Chr(13)
    SQL = SQL + " GROUP BY G.Empresa," + Chr(13)
    SQL = SQL + "          G.Data," + Chr(13)
    SQL = SQL + "          G.Documento" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivStFemTmp_EE ON " + "T" + UsuarioCodigo + "_LivStFemTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivStFemTmp_Dt ON " + "T" + UsuarioCodigo + "_LivStFemTmp (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    Screen.MousePointer = 0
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
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = " SELECT V.Codigo,V.Fantasia AS Nome " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivStFemTmp P,CadEmpresa V" + Chr(13)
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
        SQL = "SELECT Tipo AS Codigo" + Chr(13)
        SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivStFemTmp" + Chr(13)
        SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "Empresa") + Chr(13)
        SQL = SQL + " GROUP BY Tipo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                     Lista(Index).AddItem (Left(TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                Else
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
    '****************************************************************************************************************************
End Function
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
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabelas Auxiliares..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
    SQL = SQL + "  SELECT Codigo AS Empresa ," + Chr(13)
    SQL = SQL + MSqlStr("PERÍODO : " + TxtDataMin + " a " + TxtDataMax) + " AS Periodo" + Chr(13)
    SQL = SQL + " FROM CadEmpresa"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivStFemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Movimento ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivStFemRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivStFemTmp" + Chr(13)
    SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "Tipo") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indices"
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivStFemRel_EE ON " + "T" + UsuarioCodigo + "_LivStFemRel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivStFemRel_Dt  ON " + "T" + UsuarioCodigo + "_LivStFemRel (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
     SQL = " CREATE INDEX IX_LivStFemRel_Tp  ON " + "T" + UsuarioCodigo + "_LivStFemRel (Tipo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
