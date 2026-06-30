VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivEstMod3BaseFisico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Modelo 3 - Base Estoque Físico"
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
   Icon            =   "FrmLivEstMod3BaseFisico.frx":0000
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
      Begin VB.CheckBox ChkTipo 
         Caption         =   "Tributados"
         Height          =   225
         Index           =   0
         Left            =   150
         TabIndex        =   15
         Top             =   4140
         Value           =   1  'Checked
         Width           =   1365
      End
      Begin VB.CheckBox ChkTipo 
         Caption         =   "Isentos"
         Height          =   225
         Index           =   1
         Left            =   1980
         TabIndex        =   16
         Top             =   4140
         Value           =   1  'Checked
         Width           =   945
      End
      Begin VB.CheckBox ChkTipo 
         Caption         =   "Outras"
         Height          =   225
         Index           =   2
         Left            =   3660
         TabIndex        =   17
         Top             =   4140
         Value           =   1  'Checked
         Width           =   855
      End
      Begin VB.CommandButton CmdImpCancel 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   2760
         Picture         =   "FrmLivEstMod3BaseFisico.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpOK 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   90
         Picture         =   "FrmLivEstMod3BaseFisico.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   24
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
         Height          =   2880
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5080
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
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   330
            Width           =   4035
         End
         Begin VB.Label LblListaRelTool 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            Caption         =   "LblListaRelTool"
            Height          =   195
            Left            =   180
            TabIndex        =   3
            Top             =   2580
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4650
         TabIndex        =   4
         Top             =   180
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
         Begin VB.ListBox ListaSetorSelecionado 
            ForeColor       =   &H00000000&
            Height          =   4890
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   11
            Top             =   550
            Width           =   3000
         End
         Begin VB.ListBox ListaSetor 
            ForeColor       =   &H00000000&
            Height          =   4890
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   6
            Top             =   550
            Width           =   3000
         End
         Begin VB.PictureBox CmdSetorOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   3250
            Picture         =   "FrmLivEstMod3BaseFisico.frx":091E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   9
            ToolTipText     =   "Filtrar"
            Top             =   3330
            Width           =   300
         End
         Begin VB.PictureBox CmdSetorNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   3250
            Picture         =   "FrmLivEstMod3BaseFisico.frx":0AE8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3030
            Width           =   300
         End
         Begin VB.PictureBox CmdSetorTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   3250
            Picture         =   "FrmLivEstMod3BaseFisico.frx":0CB2
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "Selecionar Todos"
            Top             =   2730
            Width           =   300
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
            TabIndex        =   12
            Top             =   5760
            Width           =   6615
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3705
            TabIndex        =   10
            Top             =   300
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SETORES"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   5
            Top             =   300
            Width           =   3000
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1305
         Left            =   90
         TabIndex        =   18
         Top             =   4350
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   2302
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
         Begin VB.TextBox TxtEntIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2820
            MaxLength       =   10
            TabIndex        =   22
            Top             =   480
            Width           =   1400
         End
         Begin VB.TextBox TxtDesejado 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1530
            MaxLength       =   10
            TabIndex        =   20
            Top             =   150
            Width           =   2685
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Produto de Ajuste"
            Height          =   270
            Left            =   120
            TabIndex        =   23
            Top             =   900
            Width           =   4080
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Produto de Ajuste :"
            Height          =   210
            Left            =   150
            TabIndex        =   21
            Top             =   510
            Width           =   1380
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Valor Desejado :"
            Height          =   210
            Left            =   120
            TabIndex        =   19
            Top             =   150
            Width           =   1200
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   915
         Left            =   90
         TabIndex        =   13
         Top             =   3150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1614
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
         Begin VB.Label LblTotal 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "TOTAL :                           0,00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   330
            Left            =   240
            TabIndex        =   14
            Top             =   300
            Width           =   3795
         End
      End
   End
End
Attribute VB_Name = "FrmLivEstMod3BaseFisico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'****************************************************************************************************************************
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    CarregaSetor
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
    Me.Caption = Titulo
    LblListaRelTool.Caption = Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41))
End Sub
'*********************************************************************************************************************************
'**************************************************  Setor ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaSetor()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoSetor " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaSetor.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaSetor_DblClick()
    Lista = ListaSetor
    If Lista = "" Then Exit Sub
    ListaSetorSelecionado.AddItem (Lista)
    ListaSetor.RemoveItem (ListaSetor.ListIndex)
     ListaSetor.SetFocus
End Sub
Private Sub ListaSetorSelecionado_DblClick()
    Lista = ListaSetorSelecionado
    If Lista = "" Then Exit Sub
    ListaSetor.AddItem (Lista)
    ListaSetorSelecionado.RemoveItem (ListaSetorSelecionado.ListIndex)
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub ListaSetor_Click()
    LblDisp = ListaSetor
End Sub
Private Sub ListaSetorSelecionado_Click()
    LblDisp = ListaSetorSelecionado
End Sub
Private Sub CmdSetorTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaSetor.ListCount - 1
        ListaSetorSelecionado.AddItem (ListaSetor.List(A))
    Next A
     ListaSetor.Clear
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub CmdSetorNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaSetorSelecionado.ListCount - 1
        ListaSetor.AddItem (ListaSetorSelecionado.List(A))
    Next A
    ListaSetorSelecionado.Clear
    ListaSetor.SetFocus
End Sub
Private Sub CmdSetorOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaSetorSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Setor ...", vbInformation, "Atenção ! ! !"
        ListaSetor.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroSetorTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroSetorTmp" + Chr(13)
    SQL = SQL + " (Setor   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroSetorTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaSetorSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaSetorSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Setor ON " + UsuarioOracle + ".FiltroSetorTmp (Setor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Totalizar
    '****************************************************************************************************************************
End Sub
Private Sub Totalizar()
    LblTotal = "Aguarde ... Totalizando"
    DoEvents
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela EstMod3Rel ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstMod3Rel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstMod3Rel" + Chr(13)
    SQL = SQL + " AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Produto AS Codigo , " + Chr(13)
    SQL = SQL + " Final AS Quantidade , " + Chr(13)
    SQL = SQL + " FinalCm AS Reposicao," + Chr(13)
    SQL = SQL + " Icms AS IcmsVenda," + Chr(13)
    SQL = SQL + " Icms AS IcmsDif," + Chr(13)
    SQL = SQL + " FinalCm AS IcmsValor," + Chr(13)
    SQL = SQL + " Icms AS Pis," + Chr(13)
    SQL = SQL + " FinalCm AS PisValor," + Chr(13)
    SQL = SQL + " Icms AS Cofins," + Chr(13)
    SQL = SQL + " FinalCm AS CofinsValor," + Chr(13)
    SQL = SQL + " FinalCm AS Custo," + Chr(13)
    SQL = SQL + " FinalCm As CustoTotal" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MascStrSql(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " (Produto,Data) IN (SELECT Produto , Max(Data)" + Chr(13)
    SQL = SQL + "                    FROM " + Chr(13)
    SQL = SQL + "                    EstMovimento " + Chr(13)
    SQL = SQL + "                    WHERE " + Chr(13)
    SQL = SQL + "                    Empresa = " + MascStrSql(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND" + Chr(13)
    SQL = SQL + "                    Data < = " + MascDataSql(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                    GROUP BY Produto" + Chr(13)
    SQL = SQL + "                                  )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Final > 0" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Produto IN (SELECT Codigo " + Chr(13)
    SQL = SQL + "             FROM " + Chr(13)
    SQL = SQL + "             CadProduto " + Chr(13)
    SQL = SQL + "             WHERE " + Chr(13)
    SQL = SQL + "             Setor IN (SELECT Setor FROM " + UsuarioOracle + ".FiltroSetorTmp)" + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    If ChkTipo(0).Value = 1 Then
        SQL = SQL + " AND"
        SQL = SQL + " Produto IN (SELECT Cadproduto.Codigo " + Chr(13)
        SQL = SQL + "             FROM " + Chr(13)
        SQL = SQL + "             CadProduto,CadprodutoDepartamento " + Chr(13)
        SQL = SQL + "             WHERE " + Chr(13)
        SQL = SQL + "             CadProduto.Departamento = CadprodutoDepartamento.Codigo" + Chr(13)
        SQL = SQL + "             AND" + Chr(13)
        SQL = SQL + "             CadprodutoDepartamento.Isentas = 0" + Chr(13)
        SQL = SQL + "             AND" + Chr(13)
        SQL = SQL + "             CadprodutoDepartamento.Outras = 0" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
    End If
    If ChkTipo(1).Value = 1 Then
        SQL = SQL + " AND"
        SQL = SQL + " Produto IN (SELECT Cadproduto.Codigo " + Chr(13)
        SQL = SQL + "             FROM " + Chr(13)
        SQL = SQL + "             CadProduto,CadprodutoDepartamento " + Chr(13)
        SQL = SQL + "             WHERE " + Chr(13)
        SQL = SQL + "             CadProduto.Departamento = CadprodutoDepartamento.Codigo" + Chr(13)
        SQL = SQL + "             AND" + Chr(13)
        SQL = SQL + "             CadprodutoDepartamento.Isentas <> 0" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
    End If
    If ChkTipo(2).Value = 1 Then
        SQL = SQL + " AND"
        SQL = SQL + " Produto IN (SELECT Cadproduto.Codigo " + Chr(13)
        SQL = SQL + "             FROM " + Chr(13)
        SQL = SQL + "             CadProduto,CadprodutoDepartamento " + Chr(13)
        SQL = SQL + "             WHERE " + Chr(13)
        SQL = SQL + "             CadProduto.Departamento = CadprodutoDepartamento.Codigo" + Chr(13)
        SQL = SQL + "             AND" + Chr(13)
        SQL = SQL + "             CadprodutoDepartamento.Outras <> 0" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
   '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + UsuarioOracle + ".EstMod3Rel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Zerando Valores ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".EstMod3Rel SET" + Chr(13)
    SQL = SQL + " Reposicao=0," + Chr(13)
    SQL = SQL + " IcmsVenda=0," + Chr(13)
    SQL = SQL + " IcmsDif=0," + Chr(13)
    SQL = SQL + " IcmsValor=0," + Chr(13)
    SQL = SQL + " Pis=0," + Chr(13)
    SQL = SQL + " PisValor=0," + Chr(13)
    SQL = SQL + " Cofins=0," + Chr(13)
    SQL = SQL + " CofinsValor=0," + Chr(13)
    SQL = SQL + " Custo=0," + Chr(13)
    SQL = SQL + " CustoTotal=0"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstMod3Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela EstMod3Tmp ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE EstMod3Tmp" + Chr(13)
    SQL = SQL + " AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " ReposicaoUn," + Chr(13)
    SQL = SQL + " Icms" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CadProdutoCusto" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MascStrSql(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " (Codigo,Data) IN (SELECT Codigo , Max(Data)" + Chr(13)
    SQL = SQL + "                  FROM" + Chr(13)
    SQL = SQL + "                  CadProdutoCusto" + Chr(13)
    SQL = SQL + "                  WHERE" + Chr(13)
    SQL = SQL + "                  Empresa = " + MascStrSql(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND" + Chr(13)
    SQL = SQL + "                  Data < = " + MascDataSql(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                  GROUP BY Codigo" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " ReposicaoUn >0"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
   '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + UsuarioOracle + ".EstMod3Tmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Custo de Reposição ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE EstMod3Rel SET" + Chr(13)
    SQL = SQL + " Reposicao = (SELECT ReposicaoUn FROM EstMod3Tmp" + Chr(13)
    SQL = SQL + "              WHERE" + Chr(13)
    SQL = SQL + "              EstMod3Rel.Codigo = EstMod3Tmp.Codigo" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1 FROM EstMod3Tmp" + Chr(13)
    SQL = SQL + "               WHERE EstMod3Rel.Codigo = EstMod3Tmp.Codigo" + Chr(13)
    SQL = SQL + "             )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstMod3AliqTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela EstMod3AliqTmp ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstMod3AliqTmp" + Chr(13)
    SQL = SQL + " AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " CadProduto.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " CadProdutoDepartamento.Aliquota AS IcmsVenda," + Chr(13)
    SQL = SQL + " CadProduto.CreditoPisPer AS Pis," + Chr(13)
    SQL = SQL + " CadProduto.CreditoCofinsPer AS Cofins" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CadProdutoDepartamento , CadProduto" + Chr(13)
    SQL = SQL + " Where" + Chr(13)
    SQL = SQL + " CadProdutoDepartamento.Codigo = CadProduto.Departamento"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
   '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + UsuarioOracle + ".EstMod3AliqTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Percentuais Icms,Pis e Cofins ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".EstMod3Rel SET" + Chr(13)
    SQL = SQL + " IcmsVenda = (SELECT IcmsVenda FROM EstMod3AliqTmp" + Chr(13)
    SQL = SQL + "              WHERE" + Chr(13)
    SQL = SQL + "              EstMod3Rel.Codigo = EstMod3AliqTmp.Codigo" + Chr(13)
    SQL = SQL + "             )," + Chr(13)
    SQL = SQL + " Pis       = (SELECT Pis FROM EstMod3AliqTmp" + Chr(13)
    SQL = SQL + "              WHERE" + Chr(13)
    SQL = SQL + "              EstMod3Rel.Codigo = EstMod3AliqTmp.Codigo" + Chr(13)
    SQL = SQL + "             )," + Chr(13)
    SQL = SQL + " Cofins    = (SELECT Cofins FROM EstMod3AliqTmp" + Chr(13)
    SQL = SQL + "              WHERE" + Chr(13)
    SQL = SQL + "              EstMod3Rel.Codigo = EstMod3AliqTmp.Codigo" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + " WHERE  EXISTS  (SELECT 1 FROM EstMod3AliqTmp" + Chr(13)
    SQL = SQL + "                 WHERE EstMod3Rel.Codigo = EstMod3AliqTmp.Codigo" + Chr(13)
    SQL = SQL + "                )"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    Me.Caption = "Ajustando Percentuais Diferença de Icms ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".EstMod3Rel SET" + Chr(13)
    SQL = SQL + " IcmsDif = (SELECT Icm FROM CadProduto" + Chr(13)
    SQL = SQL + "            WHERE" + Chr(13)
    SQL = SQL + "            EstMod3Rel.Codigo = CadProduto.Codigo" + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE  EXISTS  (SELECT 1 FROM CADPRODUTO" + Chr(13)
    SQL = SQL + "                 WHERE EstMod3Rel.Codigo = CadProduto.Codigo" + Chr(13)
    SQL = SQL + "                 )"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    Me.Caption = "Totalizando Valores de Impostos ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".EstMod3Rel SET" + Chr(13)
    SQL = SQL + " IcmsValor = Reposicao * (IcmsVenda-IcmsDif)/100," + Chr(13)
    SQL = SQL + " PisValor = Reposicao * Pis/100," + Chr(13)
    SQL = SQL + " CofinsValor = Reposicao * Cofins/100"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    Me.Caption = "Totalizando Custo Unitario e Total ...": DoEvents
   '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".EstMod3Rel SET" + Chr(13)
    SQL = SQL + " Custo = Reposicao - IcmsValor - PisValor - CofinsValor," + Chr(13)
    SQL = SQL + " CustoTotal = Quantidade * (Reposicao - IcmsValor - PisValor - CofinsValor)"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    Me.Caption = "Totalizando Custo Unitario e Total ...": DoEvents
   '****************************************************************************************************************************
    SQL = " SELECT SUM(CustoTotal) AS Total FROM " + UsuarioOracle + ".EstMod3Rel"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblTotal.Caption = "TOTAL: R$ " + MFormat(TblCons("Total"), "999999999.99#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
     Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    
End Sub
Private Sub Desejado_GotFocus()
    Desejado.SelStart = 0
    Desejado.SelLength = Len(Desejado.Text)
End Sub
Private Sub Desejado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub Desejado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "." Then KeyAscii = Asc(",")
    If Chr(KeyAscii) = "," Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub Desejado_LostFocus()
    MascTip = "##/##/####": MascCpo = Desejado.Text: Mascara: Desejado.Text = MascRet
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Dim LjQtd(20) As Double
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbInformation, "Atenção"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaMesAnoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um MesAno ...", vbInformation, "Atenção"
        ListaMesAno.SetFocus
        Exit Sub
    End If
    If ListaSetorSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Registro ...", vbInformation, "Atenção"
        ListaSetor.SetFocus
        Exit Sub
    End If
   '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    If OptAberto.Value = False And OptBaixado.Value = False And OptGeral.Value = False Then
        MsgBox "Selecione Aberto/Baixado/Geral ...", vbExclamation, "Atenção   !!!"
        ListaSetor.SetFocus
        Exit Sub
    End If
    If Desejado = "" Or TxtEntFin = "" Then
       MsgBox "Verifique datas sem preenchimento  ou" + Chr(13) + "selecione pelo menos um Registro ...", vbExclamation, "Atenção   !!!"
       ListaSetor.SetFocus
       Exit Sub
    End If
    '*******************************************************'
    Screen.MousePointer = vbHourglass
    '*******************************************************'
    Titulo = Me.Caption
    '-------------------------------------------------------
    Me.Caption = "Analisando arquivos..."
    '-------------------------------------------------------
    SQL = "DROP TABLE " + UsuarioOracle + ".LivCiapCafRel"
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = " CREATE TABLE " + UsuarioOracle + ".LivCiapCafRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCaf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + UsuarioOracle + ".FiltroRegistroTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = "DROP TABLE " + UsuarioOracle + ".LivCiapCafItemRel"
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = " CREATE TABLE " + UsuarioOracle + ".LivCiapCafItemRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCafItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno IN (SELECT MesAno FROM " + UsuarioOracle + ".FiltroMesAnoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + UsuarioOracle + ".FiltroRegistroTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    Me.Caption = "Gerando Relatorio..."
    '-------------------------------------------------------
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

Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
