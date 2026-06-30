VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCadProdutoPraticado 
   Caption         =   "Consulta de Preços Praticados"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   FillColor       =   &H8000000F&
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H8000000F&
   Icon            =   "FrmCadProdutoPraticado.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6135
      Left            =   30
      TabIndex        =   0
      Top             =   150
      Width           =   11310
      _Version        =   65536
      _ExtentX        =   19950
      _ExtentY        =   10821
      _StockProps     =   14
      ForeColor       =   -2147483630
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1110
         Left            =   8430
         Sorted          =   -1  'True
         TabIndex        =   10
         Top             =   350
         Width           =   2750
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   1000
         Left            =   100
         Picture         =   "FrmCadProdutoPraticado.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   4950
         Width           =   5450
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   5800
         Picture         =   "FrmCadProdutoPraticado.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   4950
         Width           =   5450
      End
      Begin VB.Frame FraCodigo 
         Caption         =   "Código ou EAN do Produto :"
         Height          =   1125
         Left            =   100
         TabIndex        =   2
         Top             =   1800
         Width           =   5450
         Begin VB.TextBox TxtCodigo 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   27.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   780
            Left            =   180
            TabIndex        =   3
            Top             =   200
            Width           =   5055
         End
      End
      Begin MSComCtl2.MonthView Calendario 
         Height          =   2520
         Left            =   8640
         TabIndex        =   7
         Top             =   1860
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   4445
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   -2147483633
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShowToday       =   0   'False
         StartOfWeek     =   62455809
         TitleBackColor  =   16711680
         TitleForeColor  =   -2147483634
         TrailingForeColor=   255
         CurrentDate     =   37060
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H0000C000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EMPRESA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   6210
         TabIndex        =   12
         Top             =   300
         Width           =   1485
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EMPRESAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   8430
         TabIndex        =   11
         Top             =   120
         Width           =   2745
      End
      Begin VB.Label LblEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H0000C000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   885
         Left            =   6210
         TabIndex        =   9
         Top             =   540
         Width           =   1485
      End
      Begin VB.Label LblPrecoNome 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   100
         TabIndex        =   5
         Top             =   4470
         Width           =   5450
      End
      Begin VB.Label LblPreco 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   945
         Left            =   105
         TabIndex        =   4
         Top             =   3540
         Width           =   5445
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2520
         Left            =   5700
         Picture         =   "FrmCadProdutoPraticado.frx":0EDE
         Stretch         =   -1  'True
         Top             =   1920
         Width           =   2520
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "00/00/0000"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   1300
         Left            =   120
         TabIndex        =   1
         Top             =   200
         Width           =   5450
      End
   End
End
Attribute VB_Name = "FrmCadProdutoPraticado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Calendario.Value = Format(Date, "DD/MM/YYYY")
    LblData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
      '****************************************************************************************************************************
    SQL = "SELECT Codigo , Fantasia FROM CadEmpresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.ListIndex = A
           Exit For
        End If
    Next A
    LblEmpresa = TblWorkEmp("Empresa")
End Sub
Private Sub ListaEmpresa_Click()
    LblEmpresa = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
    Preco
End Sub
Private Sub Calendario_SelChange(ByVal StartDate As Date, ByVal EndDate As Date, Cancel As Boolean)
    LblData = Format(Calendario.Value, "DD/MM/YYYY")
    Preco
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    MensStatusBar ""
    If Len(TxtCodigo) <> 0 Then
        DescricaoProduto
    End If
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub DescricaoProduto()
    If TxtCodigo = "" Then Exit Sub
    If Len(TxtCodigo) <= 7 Then
        Codigo = PFormat(TxtCodigo, "#####-#")
    Else
        Codigo = ""
    End If
    Ean = PFormat(TxtCodigo, "#############")
    '********************************************************************************************************
    SQL = "SELECT Codigo,SUBSTR(NomeComplementar,1,40) AS Nome  FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    SQL = SQL + " AND  " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(Codigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "SELECT Codigo,SUBSTR(NomeComplementar,1,40) AS Nome  FROM CadProduto" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " (Ean = " + AspTip + Ean + AspTip
        SQL = SQL + " OR " + Chr(13)
        SQL = SQL + " Ean13 = " + AspTip + Ean + AspTip + ")"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
    End If
    If Not (TblCons.EOF) Then
        TxtCodigo = TblCons("Codigo")
        ProdInd = TblCons("Nome") + Space(40) + "  " + TblCons("Codigo")
        LblPrecoNome.Caption = Trim(Left(ProdInd, 40))
    Else
        MsgBox "Não Cadastrado ou é Produto do Setor de Almoxarifado", vbExclamation, "Atenção  !!!"
        TxtCodigo.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
    Preco
  
End Sub
Private Sub Preco()
    '********************************************************************************************************
    PrecoVenda = VerificarPrecoVenda(TxtCodigo, LblEmpresa, LblData)
    '********************************************************************************************************
    LblPreco.Caption = MFormat(PrecoVenda, "R$999#,##")
    '********************************************************************************************************
     SQL = " SELECT Codigo FROM CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(LblEmpresa) + Chr(13)
    SQL = SQL + " AND   PromocaoInicio <= " + MSqlDat(LblData) + Chr(13)
    SQL = SQL + " AND   PromocaoFinal >= " + MSqlDat(LblData)
    Set TblConsProm = AbreTabela.SqlSELECT(SQL)
    If TblConsProm.EOF Then
        LblPreco.BackColor = &HFFFF&
        LblPrecoNome.BackColor = &HFFFF&
        LblPreco.ForeColor = &H80000012
        LblPrecoNome.ForeColor = &H80000012
    Else
        LblPreco.BackColor = &HFF&
        LblPrecoNome.BackColor = &HFF&
        LblPreco.ForeColor = &H80000005
        LblPrecoNome.ForeColor = &H80000005
    End If
    Set TblConsProm = Nothing
    '********************************************************************************************************
End Sub
Private Sub CmdOk_Click()
    TxtCodigo = ""
    LblPreco.Caption = ""
    LblPrecoNome = ""
    TxtCodigo.SetFocus
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub




