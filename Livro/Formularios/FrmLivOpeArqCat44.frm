VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOpeArqCat44 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Arquivo do Livro Fiscal CAT-44 28/03/2008"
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
   Icon            =   "FrmLivOpeArqCat44.frx":0000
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
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   10080
         TabIndex        =   25
         Top             =   5820
         Width           =   385
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   5600
         TabIndex        =   11
         Top             =   5800
         Width           =   4410
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4100
         TabIndex        =   2
         Top             =   200
         Width           =   7035
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3180
            Picture         =   "FrmLivOpeArqCat44.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3540
            Picture         =   "FrmLivOpeArqCat44.frx":0A94
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   2700
            Width           =   350
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1530
            Left            =   300
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   3350
            Width           =   6400
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2160
            Left            =   300
            Sorted          =   -1  'True
            TabIndex        =   4
            Top             =   450
            Width           =   6400
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   300
            TabIndex        =   7
            Top             =   3105
            Width           =   6400
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   300
            TabIndex        =   3
            Top             =   195
            Width           =   6400
         End
      End
      Begin VB.Frame Frame2 
         Height          =   5445
         Left            =   150
         TabIndex        =   1
         Top             =   90
         Width           =   3855
         Begin VB.CheckBox ChkExistente 
            Caption         =   "UTILIZAR DADOS JÁ EXISTÊNTES"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   465
            Left            =   180
            TabIndex        =   24
            Top             =   2610
            Width           =   3435
         End
         Begin VB.CommandButton CmdCalcularFinal 
            Caption         =   "Calculo Final"
            Height          =   555
            Left            =   90
            Picture         =   "FrmLivOpeArqCat44.frx":0C5E
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Calcular Final"
            Top             =   4080
            Width           =   3675
         End
         Begin VB.CommandButton CmdCalcular 
            Height          =   345
            Left            =   3360
            Picture         =   "FrmLivOpeArqCat44.frx":11E8
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Calcular"
            Top             =   3600
            Width           =   345
         End
         Begin VB.TextBox TxtImposto 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1590
            Locked          =   -1  'True
            MaxLength       =   30
            TabIndex        =   21
            Top             =   4890
            Width           =   2130
         End
         Begin VB.CheckBox ChkRecalcular 
            Caption         =   "RECALCULAR O VALOR DO IMPOSTO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   525
            Left            =   180
            TabIndex        =   18
            Top             =   3030
            Width           =   3465
         End
         Begin VB.TextBox TxtParcela 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2250
            MaxLength       =   30
            TabIndex        =   17
            Top             =   2070
            Width           =   420
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   585
            Left            =   660
            TabIndex        =   13
            Top             =   1380
            Width           =   2535
            _Version        =   65536
            _ExtentX        =   4471
            _ExtentY        =   1032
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
            Begin VB.OptionButton OptRemessa 
               Caption         =   "Substitutivo "
               Height          =   210
               Index           =   1
               Left            =   1050
               TabIndex        =   15
               Top             =   240
               Width           =   1215
            End
            Begin VB.OptionButton OptRemessa 
               Caption         =   "Normal"
               Height          =   210
               Index           =   0
               Left            =   180
               TabIndex        =   14
               Top             =   240
               Value           =   -1  'True
               Width           =   855
            End
         End
         Begin VB.Label LblImpostoVR 
            AutoSize        =   -1  'True
            Caption         =   "&Imposto Calculado:"
            Height          =   210
            Left            =   120
            TabIndex        =   20
            Top             =   4920
            Width           =   1350
         End
         Begin VB.Label LblImposto 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   180
            TabIndex        =   19
            Top             =   3630
            Width           =   3465
         End
         Begin VB.Label LblUtilizado 
            AutoSize        =   -1  'True
            Caption         =   "&Num.Parcelas:"
            Height          =   210
            Left            =   930
            TabIndex        =   16
            Top             =   2100
            Width           =   1035
         End
         Begin VB.Image Image1 
            Height          =   1200
            Left            =   120
            Picture         =   "FrmLivOpeArqCat44.frx":1772
            Stretch         =   -1  'True
            Top             =   180
            Width           =   3630
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   10650
         TabIndex        =   12
         ToolTipText     =   "Sair"
         Top             =   5655
         Width           =   465
         _Version        =   65536
         _ExtentX        =   820
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivOpeArqCat44.frx":D07C
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   405
         TabIndex        =   9
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5655
         Width           =   3375
         _Version        =   65536
         _ExtentX        =   5953
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivOpeArqCat44.frx":D396
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   4100
         Top             =   5250
         Visible         =   0   'False
         Width           =   7050
         _ExtentX        =   12435
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivOpeArqCat44.frx":D6B0
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4000
         TabIndex        =   10
         Top             =   5805
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmLivOpeArqCat44"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim TblConsEmpresa As Recordset
Dim TblConsLivEmpresa As Recordset
Dim TblConsEmpresaCep As Recordset
Dim Titulo As String
Dim Sort As String
Dim Okk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Cat44")) Then
        MkDir ("F:\Cat44")
    End If
    TxtArquivo = UCase("F:\Cat44\Cat44" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("Cat44" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    CarregarEmpresa
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
       MsgBox "Não há Movimento para esta Data ...", vbExclamation, "Atenção !!!"
       CmdImpCancel_Click
       Exit Sub
    End If
    '****************************************************************************************************************************
    TxtImposto.Locked = True
    CmdCalcular.Visible = False
    CmdCalcularFinal.Visible = False
    TxtImposto.Locked = True
    CmdCalcular.Visible = False
    CmdCalcularFinal.Visible = False
    LblImpostoVR.Visible = False
    TxtImposto.Visible = False
    Okk = True
    '****************************************************************************************************************************
    Titulo = Me.Caption
End Sub
Private Sub CarregarEmpresa()
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT Empresa FROM LivCat44" + Chr(13)
    SQL = SQL + "                  WHERE Data = " + MsqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                  GROUP BY Empresa" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Codigo") <> TblWorkEmp("Empresa") Then
                ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
            Else
                ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
            End If
            TblCons.MoveNext
        Wend
    Else
        Me.Hide
        MsgBox "Não há Movimento para esta Data ...", vbExclamation, "Atenção !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtParcela_GotFocus()
    If TxtParcela = "" Then TxtParcela = "10"
    TxtParcela.SelStart = 0
    TxtParcela.SelLength = Len(TxtParcela)
    TxtParcela.BackColor = &H80000016
End Sub
Private Sub TxtParcela_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParcela_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtParcela_LostFocus()
    TxtParcela.BackColor = &H80000005
End Sub
Private Sub CmdCalcular_Click()
    If MVal(TxtImposto) = 0 Then
        MsgBox "Informe o Valor do Imposto", vbExclamation, "Atenção !!!"
        TxtImposto = LblImposto
        TxtImposto = MFormat(MVal(TxtImposto), "99999999.99#,##")
        TxtImposto.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE LivCat44 SET " + Chr(13)
    SQL = SQL + " ValorIcms = ROUND(ValorIcms / " + MSqlNum(MVal(LblImposto)) + " * " + MSqlNum(MVal(TxtImposto)) + " ,2) ," + Chr(13)
    SQL = SQL + " PuueTotal = ROUND(PuueTotal / " + MSqlNum(MVal(LblImposto)) + " * " + MSqlNum(MVal(TxtImposto)) + " ,2) "
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivCat44 SET " + Chr(13)
    SQL = SQL + " Puue = PuueTotal / Estoque" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + " AND Estoque > 0 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorIcms) FROM LivCat44"
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblImposto = MFormat(TblCons(0), "99999999.99#,##")
    Set TblCons = Nothing
    Okk = True
End Sub
Private Sub CmdCalcularFinal_Click()
    Dif = MVal(LblImposto) - MVal(TxtImposto)
    '****************************************************************************************************************************
    SQL = "SELECT ROWID FROM ( " + Chr(13)
    SQL = SQL + "              SELECT ValorIcms,ROWID FROM LivCat44 " + Chr(13)
    SQL = SQL + "              " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + "              AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + "              AND  ValorIcms > 0" + Chr(13)
    SQL = SQL + "              ORDER BY  ValorIcms DESC" + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE ROWNUM = 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivCat44 SET ValorIcms = ValorIcms - " + MSqlNum(Dif) + Chr(13)
    SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons(0))
    AbreTabela.SqlSELECT (SQL)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorIcms) FROM LivCat44"
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblImposto = MFormat(TblCons(0), "99999999.99#,##")
    Set TblCons = Nothing
    Okk = True
End Sub
Private Sub TxtImposto_GotFocus()
    TxtImposto.SelStart = 0
    TxtImposto.SelLength = Len(TxtImposto)
    TxtImposto.BackColor = &H80000016
End Sub
Private Sub TxtImposto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImposto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImposto_LostFocus()
    TxtImposto.BackColor = &H80000005
    TxtImposto = MFormat(MVal(TxtImposto), "99999999.99#,##")
End Sub
Private Sub ListaEmpresa_DblClick()
    Index = ListaEmpresa.ListIndex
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
    On Error Resume Next
    ListaEmpresa.TopIndex = Index
    ListaEmpresa.ListIndex = Index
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
Private Sub ChkRecalcular_Click()
    If ChkRecalcular.Value = 1 Then
        TxtImposto.Locked = False
        CmdCalcular.Visible = True
        CmdCalcularFinal.Visible = True
        LblImpostoVR.Visible = True
        TxtImposto.Visible = True
        Okk = False
    Else
        TxtImposto.Locked = True
        CmdCalcular.Visible = False
        CmdCalcularFinal.Visible = False
        LblImpostoVR.Visible = False
        TxtImposto.Visible = False
        Okk = True
    End If
    If IntegracaoTerceiros = True Then CmdCalcular.Visible = False
End Sub
Private Sub CmdImpOk_Click()
     If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
     If ListaEmpresaSelecionado.ListCount = 0 Then ListaEmpresa.SetFocus: Exit Sub
     If MVal(TxtParcela) = 0 Then TxtParcela.SetFocus: Exit Sub
     '****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
     Dim Total As Double
     Dim TotalST As Double
     '****************************************************************************************************************************
     '********************************************* EMPRESA **********************************************************************
     '****************************************************************************************************************************
     SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
     Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
     Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
     Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     SQL = "SELECT COUNT(*) FROM LivCat44 "
     SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
     SQL = SQL + " AND Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
     'SQL = SQL + " AND Codigo = '20320-3'"       'TESTE
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     QtdRegTp2 = TblCons(0)
     Set TblCons = Nothing
     '****************************************************************************************************************************
     If Okk = True Then Open TxtArquivo For Output As #1
     '****************************************************************************************************************************
     '********************************************* REGISTRO 1 *******************************************************************
     '****************************************************************************************************************************
     Me.Caption = "Processando : REGISTRO 1  "
     '****************************************************************************************************************************
     If Okk = True Then Print #1, "1"; "|";                                                                                                     'TIPO
     MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
     If Okk = True Then Print #1, MascRet; "|";                                                                                                 'CNPJCPF
     MascTip = "9999999999999#": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
     If Okk = True Then Print #1, Trim(MascRet); "|";                                                                                           'IE
     If Okk = True Then Print #1, TblConsEmpresa("Nome"); "|";                                                                                  'NOME
     If OptRemessa(0).Value = True Then
         If Okk = True Then Print #1, "1"; "|";                                                                                                 'NORMAL
     Else
         If Okk = True Then Print #1, "2"; "|";                                                                                                 'SUBSTITUTIVO
     End If
     If Okk = True Then Print #1, CStr(QtdRegTp2); "|";                                                                                         'QTD.RegistroS TIPO 2
     If Okk = True Then Print #1, Format(TblWorkEmp("Data"), "DD/MM/YYYY")                                                                      'DATA
     '****************************************************************************************************************************
     '********************************************* REGISTRO 2 *******************************************************************
     '****************************************************************************************************************************
     Me.Caption = "Processando : REGISTRO 2"
     '****************************************************************************************************************************
     SQL = "SELECT L.ROWID AS ID," + Chr(13)
     SQL = SQL + " L.Codigo AS Codigo," + Chr(13)
     SQL = SQL + " L.Empresa AS Empresa," + Chr(13)
     SQL = SQL + " L.Data AS Data," + Chr(13)
     SQL = SQL + " L.Estoque AS Estoque," + Chr(13)
     SQL = SQL + " L.Puue AS Puue, " + Chr(13)
     SQL = SQL + " L.PuueTotal AS PuueTotal, " + Chr(13)
     SQL = SQL + " L.Pvv AS Pvv, " + Chr(13)
     SQL = SQL + " L.Iva AS Iva, " + Chr(13)
     SQL = SQL + " L.ValorIcms AS ValorIcms," + Chr(13)
     SQL = SQL + " P.CF AS CF," + Chr(13)
     SQL = SQL + " P.Nome AS Nome," + Chr(13)
     SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
     SQL = SQL + " L.Aliquota" + Chr(13)
     SQL = SQL + " FROM LivCat44 L,CadProduto P " + Chr(13)
     SQL = SQL + " WHERE L.Codigo = P.Codigo " + Chr(13)
     SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
     SQL = SQL + " AND L.Data = " + MsqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
     SQL = SQL + " AND L.ValorIcms >0" + Chr(13)
     SQL = SQL + " ORDER BY L.Codigo"
     '****************************************************************************************************************************
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Value = 0
     Termometro.Max = PSqlCount(SQL)
     '****************************************************************************************************************************
     TotalIcms = 0
     '****************************************************************************************************************************
     Set TblCons44 = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons44.EOF) Then
         TblCons44.MoveFirst
         While Not (TblCons44.EOF)
             If Okk = True Then Print #1, "2"; "|";                                                                                               'TIPO
             If Okk = True Then Print #1, TblCons44("Codigo"); "|";                                                                               'CODIGO
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("Estoque"), "#######,###")); "|";                                                'QUANTIDADE
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("PUUE"), "###########,##")); "|";                                                'UNITARIO
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("PuueTotal"), "############,##")); "|";                                          'TOTAL
             'Depto = Vinculo_ProdutoDepto(TblCons44("Codigo"), TblWorkEmp("Data"))
             'SQL = "SELECT Aliquota FROM CadProdutoDepartamento WHERE Codigo = " + MSqlStr(Depto)
             'Set TblConsAliq = AbreTabela.SqlSELECT(SQL)
             'Aliquota = TblConsAliq("Aliquota")
             'Set TblConsAliq = Nothing
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("Aliquota"), "###,##")); "|";                                                    'ALIQUOTA
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("IVA"), "###########,##")); "|";                                                 'IVA
             If Okk = True Then Print #1, Trim(MFormat(TblCons44("PVV"), "###########,##")); "|";                                                 'PVV
             '********************************************************************************************************************
             Imposto = TblCons44("ValorIcms")
             '********************************************************************************************************************
             If Okk = True Then Print #1, Trim(MFormat(Imposto, "###########,##")); "|";                                                         'Imposto
             '********************************************************************************************************************
             TotalIcms = TotalIcms + Imposto
             '********************************************************************************************************************
             CF = MNull(TblCons44("CF"))
             Nome = TblCons44("Nome")
             Unidade = MNull(TblCons44("Unidade"))
             '********************************************************************************************************************
             If Okk = True Then Print #1, CF; "|";                                                                                               'CF
             If Okk = True Then Print #1, Nome; "|";                                                                                             'NOME
             If Okk = True Then Print #1, Unidade                                                                                                'UNIDADE
             '********************************************************************************************************************
             Termometro.Value = Termometro.Value + 1: DoEvents
             '********************************************************************************************************************
             TblCons44.MoveNext
         Wend
     End If
     Set TblCons44 = Nothing
     '****************************************************************************************************************************
     '********************************************* REGISTRO 3 *******************************************************************
     '****************************************************************************************************************************
     If Okk = True Then Print #1, "3"; "|";                                                                                                          'TIPO
     If Okk = True Then Print #1, Trim(MFormat(0, "############,##")); "|";                                                                          'TOTAL  ICMS APROVEITADO
     If Okk = True Then Print #1, Trim(MFormat(TotalIcms, "############,##")); "|";                                                                  'TOTAL  ICMS DEVIDO
     If Okk = True Then Print #1, Trim(MFormat(TotalIcms, "############,##")); "|";                                                                  'TOTAL  ICMS A RECOLHER
     If Okk = True Then Print #1, Trim(TxtParcela)                                                                                                   'PARCELAS
     '****************************************************************************************************************************
     If Okk = False Then
        '*************************************************************************************************************************
        LblImposto = MFormat(MVal(TotalIcms), "99999999.99#,##")
        TxtImposto = LblImposto
        '*************************************************************************************************************************
        Screen.MousePointer = 0
        TxtImposto.SetFocus
        Exit Sub
     End If
    Me.Caption = "Processando : GRAVANDO " + Arq
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    'Gerando Arquivo codificação UTF-8
    '****************************************************************************************************************************
    ArqTxt = TxtArquivo
    Open ArqTxt For Input As #1
    Dim ArqUtf As New ADODB.Stream
    ArqUtf.Open
    ArqUtf.Charset = "UTF-8"
    While Not (EOF(1))
        Line Input #1, Linha
        ArqUtf.WriteText Linha, adWriteLine
    Wend
    ArquivoNovo = Left(TxtArquivo, 9) + "Cat44" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + "Utf8" + ".Txt"
    ArqUtf.SaveToFile Left(TxtArquivo, 9) + "Cat44" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + "Utf8" + ".Txt", adSaveCreateOverWrite
    ArqUtf.Close
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Me.Caption = Titulo
    RetVal = Shell("NOTEPAD.EXE " + ArquivoNovo, vbMaximizedFocus)
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtArquivo
    FrmCaminho.Show
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
