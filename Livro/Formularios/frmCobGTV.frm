VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCobGTV 
   Caption         =   "Controle de Depósito de Documentos"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11625
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmCobGTV.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11625
   Begin Threed.SSFrame FraLeitor 
      Height          =   915
      Left            =   10890
      TabIndex        =   32
      Top             =   5520
      Width           =   11325
      _Version        =   65536
      _ExtentX        =   19976
      _ExtentY        =   1614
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
      Begin VB.TextBox TxtLeitor 
         Appearance      =   0  'Flat
         BackColor       =   &H000000C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   5895
         TabIndex        =   33
         Text            =   "<64101899<0180001175>201003175310Ç"
         Top             =   330
         Width           =   3700
      End
      Begin VB.Label Label11 
         BackColor       =   &H000000C0&
         Caption         =   "------------------------------------------------------------"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   5895
         TabIndex        =   36
         Top             =   180
         Width           =   3705
      End
      Begin VB.Label Label12 
         BackColor       =   &H000000C0&
         Caption         =   "------------------------------------------------------------"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5895
         TabIndex        =   35
         Top             =   510
         Width           =   3705
      End
      Begin VB.Label LblLeitor 
         Alignment       =   2  'Center
         BackColor       =   &H000000C0&
         Caption         =   "PASSE O CHEQUE NO LEITOR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   585
         Left            =   1680
         TabIndex        =   34
         Top             =   180
         Width           =   4350
      End
   End
   Begin VB.Frame FraPrincipal 
      Height          =   6380
      Left            =   80
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      Begin VB.CheckBox ChkCmc7 
         Caption         =   "CMC7"
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   150
         TabIndex        =   31
         Top             =   5100
         Width           =   795
      End
      Begin VB.TextBox TxtDeposito 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   315
         Left            =   9750
         MaxLength       =   10
         TabIndex        =   16
         Top             =   2910
         Width           =   1485
      End
      Begin VB.CheckBox ChkDocumento 
         Height          =   225
         Left            =   90
         TabIndex        =   7
         ToolTipText     =   "Selecionar e DesSelecionar Todos os Registros"
         Top             =   2400
         Width           =   215
      End
      Begin VB.CheckBox ChkGtv 
         Height          =   225
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Selecionar e DesSelecionar Todos os Registros"
         Top             =   435
         Width           =   215
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Gravar"
         Height          =   700
         Left            =   3960
         Picture         =   "frmCobGTV.frx":0CCA
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5580
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   700
         Left            =   7770
         Picture         =   "frmCobGTV.frx":1594
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   5580
         Width           =   3500
      End
      Begin VB.CommandButton CmdVisualizar 
         Caption         =   "&Relatório"
         Height          =   700
         Left            =   120
         Picture         =   "frmCobGTV.frx":189E
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5580
         Width           =   3500
      End
      Begin VB.Frame Frame1 
         Height          =   2250
         Left            =   8730
         TabIndex        =   17
         Top             =   3210
         Width           =   2600
         Begin VB.TextBox TxtTipoMovimento 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1900
            MaxLength       =   3
            TabIndex        =   19
            Top             =   150
            Width           =   615
         End
         Begin VB.TextBox TxtBanco 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1900
            MaxLength       =   10
            TabIndex        =   21
            Top             =   880
            Width           =   615
         End
         Begin VB.Label LblBancoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   22
            Top             =   1250
            Width           =   2490
         End
         Begin VB.Label LblTipomovimentoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   20
            Top             =   510
            Width           =   2490
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Banco Financeiro : "
            Height          =   210
            Left            =   100
            TabIndex        =   29
            Top             =   880
            Width           =   1395
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Total :"
            Height          =   210
            Left            =   100
            TabIndex        =   23
            Top             =   1650
            Width           =   435
         End
         Begin VB.Label LblTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   50
            TabIndex        =   24
            Top             =   1850
            Width           =   2490
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo de Movimento : "
            Height          =   210
            Left            =   100
            TabIndex        =   18
            Top             =   180
            Width           =   1470
         End
      End
      Begin VB.ListBox ListaDocumento 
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
         Height          =   2400
         Left            =   100
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   2670
         Width           =   8500
      End
      Begin VB.ListBox ListaGtv 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1410
         Left            =   100
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   660
         Width           =   8500
      End
      Begin Threed.SSCommand CmdReSize 
         Height          =   255
         Left            =   0
         TabIndex        =   30
         Tag             =   "NoResize"
         ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
         Top             =   30
         Width           =   255
         _Version        =   65536
         _ExtentX        =   441
         _ExtentY        =   441
         _StockProps     =   78
         BevelWidth      =   1
         Picture         =   "frmCobGTV.frx":1BA8
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   0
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&DEPOSITO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   210
         Left            =   8820
         TabIndex        =   15
         Top             =   2940
         Width           =   795
      End
      Begin VB.Label LblTotalGtvSel 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFEF4&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3120
         TabIndex        =   5
         Top             =   2085
         Width           =   2595
      End
      Begin VB.Label LblTotalDocumentoSel 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFEF4&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3120
         TabIndex        =   11
         Top             =   5085
         Width           =   2595
      End
      Begin VB.Label LblTotalDocumento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5760
         TabIndex        =   12
         Top             =   5085
         Width           =   2850
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         Caption         =   "VENCIMENTO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   285
         Left            =   8925
         TabIndex        =   13
         Top             =   2070
         Width           =   2250
      End
      Begin VB.Label Label9 
         Caption         =   "Label9"
         Height          =   30
         Left            =   1560
         TabIndex        =   28
         Top             =   2460
         Width           =   30
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "CHEQUES AVULSOS :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1290
         TabIndex        =   10
         Top             =   5145
         Width           =   1800
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "TOTAIS DAS  GTV(s) :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   105
         TabIndex        =   4
         Top             =   2145
         Width           =   1785
      End
      Begin VB.Label LblTotalGtv 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5760
         TabIndex        =   6
         Top             =   2085
         Width           =   2850
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "01/01/2001"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   8925
         TabIndex        =   14
         Top             =   2370
         Width           =   2280
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "  LOCAL DE COBRANÇA       EE BCO  NUMERO   EMISSÃO REGISTRO            VALOR"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   195
         Left            =   190
         TabIndex        =   8
         Top             =   2430
         Width           =   8400
      End
      Begin VB.Label LblNavegacao 
         BackColor       =   &H8000000D&
         Caption         =   "  LOCAL DE COBRANÇA        NUM.GTV   GERAÇÃO           TOTAL"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   195
         Left            =   190
         TabIndex        =   2
         Top             =   435
         Width           =   8400
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   1815
         Left            =   8925
         Picture         =   "frmCobGTV.frx":2482
         Stretch         =   -1  'True
         Top             =   210
         Width           =   2250
      End
   End
End
Attribute VB_Name = "FrmCobGTV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CheckOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    FraLeitor.Left = 60
    FraLeitor.Top = 5490
    FraLeitor.Visible = False
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    LblData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '********************** READ ************************************************************************************************
    Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    DescricaoTipomovimento
    DescricaoBanco
    If TxtDeposito = "" Then TxtDeposito = MFormat(TblWorkEmp("Data"), "##/##/####")
    SelecionaGtv
End Sub
Private Sub CmdReSize_Click()
    Me.Width = Me.Width * 1.1
    Me.Height = Me.Height * 1.1
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    '****************************************************************************************************************************
    ReSizeFormMouseMove Me
    '****************************************************************************************************************************
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    '****************************************************************************************************************************
    ReSizeFormMouseMove Me
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
'*********************************************************************************************************************************
Private Sub SelecionaGtv()
    Dim TotalGtv As Double
    Dim TotalDcs As Double
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaGtv.Clear: TotalGtv = 0: TotalGtvSel = 0
    ListaDocumento.Clear: TotalDocumento = 0: TotalDocumentoSel = 0
    '****************************************************************************************************************************
    SQL = " SELECT D.Cobrador,C.Nome,L.GTV,L.Envio,SUM(D.Valor) AS Valor" + Chr(13)
    SQL = SQL + " FROM   CobDoc D,CobDocLocal L,CobCobrador C" + Chr(13)
    SQL = SQL + " WHERE D.Registro = L.Registro" + Chr(13)
    SQL = SQL + " AND   D.Cobrador = C.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Vencimento = " + MSqlDat(LblData) + Chr(13)
    SQL = SQL + " AND   D.FinanceiroOk IS NULL" + Chr(13)
    SQL = SQL + " AND   L.BaixaOk IS NULL" + Chr(13)
    SQL = SQL + " AND   D.Especie = " + MSqlStr("CH") + Chr(13)
    SQL = SQL + " AND   L.Retirada IS NULL" + Chr(13)
    SQL = SQL + " GROUP BY D.Cobrador,C.Nome,L.GTV,L.Envio"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Cobrador") + " "
            Ms = Ms + MLeftSt(TblCons("Nome"), 20) + " "
            Ms = Ms + TblCons("GTV") + " "
            Ms = Ms + Format(TblCons("Envio"), "DD/MM/YYYY") + " "
            Ms = Ms + MFormat(TblCons("Valor"), "999.999.99#,##")
            ListaGtv.AddItem (Ms)
            TotalGtv = TotalGtv + TblCons("Valor")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblTotalGtv.Caption = MFormat(TotalGtv, "999.999.99#,##")
    '****************************************************************************************************************************
    SQL = " SELECT D.Cobrador,C.Nome,D.Loja,D.Banco,D.Documento,D.Entrada,D.Registro,D.Valor AS Valor" + Chr(13)
    SQL = SQL + " FROM   CobDoc D,CobCobrador C" + Chr(13)
    SQL = SQL + " WHERE D.Cobrador = C.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Especie = " + MSqlStr("CH") + Chr(13)
    SQL = SQL + " AND   D.Vencimento = " + MSqlDat(LblData) + Chr(13)
    SQL = SQL + " AND   D.FinanceiroOk IS NULL" + Chr(13)
    SQL = SQL + " AND   D.BaixaOk IS NULL" + Chr(13)
    SQL = SQL + " AND   D.Especie = " + MSqlStr("CH") + Chr(13)
    SQL = SQL + " AND   D.Cobrador IN (" + MSqlStr("00") + "," + MSqlStr("99") + ")" + Chr(13)
    SQL = SQL + " AND   D.Registro NOT IN (SELECT Registro FROM CobDocLocal WHERE Retirada IS NULL)" + Chr(13)
    SQL = SQL + " ORDER BY  D.Cobrador,C.Nome,D.Loja,D.Banco,D.Agencia,D.Documento" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Cobrador") + " "
            Ms = Ms + MLeftSt(TblCons("Nome"), 20) + " "
            Ms = Ms + TblCons("Loja") + " "
            Ms = Ms + TblCons("Banco") + " "
            Ms = Ms + MLeftSt(TblCons("Documento"), 8) + " "
            Ms = Ms + Format(TblCons("Entrada"), "DD/MM/YY") + " "
            Ms = Ms + TblCons("Registro") + " "
            Ms = Ms + MFormat(TblCons("Valor"), "999.999.99#,##")
            ListaDocumento.AddItem (Ms)
            TotalDocumento = TotalDocumento + TblCons("Valor")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblTotalDocumento.Caption = MFormat(TotalDocumento, "999.999.99#,##")
    Screen.MousePointer = 0
End Sub
Private Sub ChkGtv_Click()
    CheckOk = True
    ListaGtv.Visible = False
    DoEvents
    If ChkGtv.Value = 0 Then
        For A = 0 To ListaGtv.ListCount - 1
            ListaGtv.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaGtv.ListCount - 1
            ListaGtv.Selected(A) = True
        Next A
    End If
    CheckOk = False
    ListaGtv.Visible = True
    DoEvents
    Totalizar
End Sub
Private Sub ChkDocumento_Click()
    CheckOk = True
    ListaDocumento.Visible = False
    DoEvents
    If ChkDocumento.Value = 0 Then
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaDocumento.ListCount - 1
            ListaDocumento.Selected(A) = True
        Next A
    End If
    CheckOk = False
    ListaDocumento.Visible = True
    DoEvents
    Totalizar
End Sub
Private Sub ListaGtv_ItemCheck(Item As Integer)
    If CheckOk = True Then Exit Sub
    Totalizar
End Sub
Private Sub ListaDocumento_ItemCheck(Item As Integer)
    If CheckOk = True Then Exit Sub
    Totalizar
End Sub
Private Sub Totalizar()
    TotalGtvSel = 0
    For A = 0 To ListaGtv.ListCount - 1
        If ListaGtv.Selected(A) = True Then
            TotalGtvSel = TotalGtvSel + MVal(Right(ListaGtv.List(A), 15))
        End If
    Next A
    '****************************************************************************************************************************
    LblTotalGtvSel.Caption = MFormat(TotalGtvSel, "999.999.99#,##")
    '****************************************************************************************************************************
    TotalDocumentoSel = 0
    For A = 0 To ListaDocumento.ListCount - 1
        If ListaDocumento.Selected(A) = True Then
            TotalDocumentoSel = TotalDocumentoSel + MVal(Right(ListaDocumento.List(A), 15))
        End If
    Next A
    '****************************************************************************************************************************
    LblTotalDocumentoSel.Caption = MFormat(TotalDocumentoSel, "999.999.99#,##")
    '****************************************************************************************************************************
    LblTotal.Caption = MFormat(TotalGtvSel + TotalDocumentoSel, "999.999.99#,##")
End Sub
Private Sub TxtTipomovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub TxtDeposito_GotFocus()
    If TxtDeposito = "" Then TxtDeposito = MFormat(TblWorkEmp("Data"), "##/##/####")
    TxtDeposito.SelStart = 0
    TxtDeposito.SelLength = Len(TxtDeposito)
    TxtDeposito.BackColor = &H80000016
End Sub
Private Sub TxtDeposito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDeposito_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDeposito_LostFocus()
    TxtDeposito.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDeposito) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDeposito: Mascara: TxtDeposito = MascRet
    End If
End Sub
Private Sub DescricaoTipomovimento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoMovimento + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipomovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipomovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBanco = ""
        FocoPoint = True
        Set Foco = Me.TxtBanco
        Transfer = "GERAL"
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        DescricaoBanco
    End If
End Sub
Private Sub DescricaoBanco()

    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       LblBancoDescricao.Caption = TblCons("Nome") + " Emp:" + TblCons("Empresa")
    Else
       LblBancoDescricao.Caption = ""
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdVisualizar_Click()
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".CobDocGtvRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CobDocGtvRel" + Chr(13)
    SQL = SQL + "(Registro         VARCHAR2(10)," + Chr(13)
    SQL = SQL + " Gtv              VARCHAR2(9)," + Chr(13)
    SQL = SQL + " Geracao          DATE," + Chr(13)
    SQL = SQL + " TipoMovimento    VARCHAR2(3)," + Chr(13)
    SQL = SQL + " Banco            VARCHAR2(3)) "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If PLstCount(ListaGtv) <> 0 Then
        SQL = " INSERT INTO " + UsuarioOracle + ".CobDocGtvRel" + Chr(13)
        SQL = SQL + "(Registro,Gtv,Geracao,TipoMovimento,Banco)" + Chr(13)
        SQL = SQL + " SELECT D.Registro,L.GTV,L.Envio," + MSqlStr(TxtTipoMovimento) + "," + MSqlStr(TxtBanco)
        SQL = SQL + " FROM   CobDoc D,CobDocLocal L" + Chr(13)
        SQL = SQL + " WHERE D.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   D.Vencimento = " + MSqlDat(LblData) + Chr(13)
        SQL = SQL + " AND   D.FinanceiroOk IS NULL" + Chr(13)
        SQL = SQL + PLstSel("A", ListaGtv, 9, "M25", True, "L.GTV")
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaDocumento) <> 0 Then
        SQL = " INSERT INTO " + UsuarioOracle + ".CobDocGtvRel" + Chr(13)
        SQL = SQL + "(Registro,Gtv,Geracao,TipoMovimento,Banco)" + Chr(13)
        SQL = SQL + " SELECT Registro,'000000000',Entrada," + MSqlStr(TxtTipoMovimento) + "," + MSqlStr(TxtBanco)
        SQL = SQL + " FROM   CobDoc" + Chr(13)
        SQL = SQL + PLstSel("W", ListaGtv, 10, "M50", True, "Registro")
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Registro ON " + UsuarioOracle + ".CobDocGtvRel (Registro,Gtv) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Gtv ON " + UsuarioOracle + ".CobDocGtvRel (Gtv,Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobGtvBaixa.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório do Controle de Depósito de Documentos"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    '****************************************************************************************************************************
     Me.Hide
     MsgSair = MsgBox("Deseja Efetivar a Baixa agora?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
     Me.Show: DoEvents
     '****************************************************************************************************************************
     If MsgSair = vbYes Then
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        For A = 0 To ListaGtv.ListCount - 1
            If ListaGtv.Selected(A) = True Then
                RegGTV = Mid(ListaGtv.List(A), 25, 9)
                '****************************************************************************************************************************
                SQL = " UPDATE CobDocLocal SET " + Chr(13)
                SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
                SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
                SQL = SQL + " Banco = " + MSqlStr(TxtBanco) + Chr(13)
                SQL = SQL + " WHERE GTV = " + MSqlStr(RegGTV)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
                SQL = " UPDATE CobDoc SET " + Chr(13)
                SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
                SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
                SQL = SQL + " BancoFin = " + MSqlStr(TxtBanco) + Chr(13) + "," + Chr(13)
                SQL = SQL + " Deposito = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
                SQL = SQL + " WHERE Registro IN (SELECT Registro FROM CobDocLocal WHERE GTV = " + MSqlStr(RegGTV) + ")"
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
            End If
        Next A
        '****************************************************************************************************************************
        For A = 0 To ListaDocumento.ListCount - 1
            If ListaDocumento.Selected(A) = True Then
                RegDoc = Mid(ListaDocumento.List(A), 50, 10)
                '****************************************************************************************************************************
                SQL = " UPDATE CobDoc SET " + Chr(13)
                SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
                SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
                SQL = SQL + " BancoFin = " + MSqlStr(TxtBanco) + Chr(13) + "," + Chr(13)
                SQL = SQL + " Deposito = " + MSqlDat(TxtDeposito) + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(RegDoc)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
            End If
        Next A
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
     End If
     '*********************** WRITE *****************************************************
     Ms = "TipoMovimento=" + TxtTipoMovimento + ","
     Ms = Ms + "BancoFin=" + TxtBancoFin
     Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
     '**********************************************************************************
     SelecionaGtv
     Totalizar
End Sub
Private Sub ChkCmc7_Click()
    TxtLeitor = ""
    If ChkCmc7.Value = 0 Then
       FraLeitor.Visible = False
       DoEvents
       ListaDocumento.SetFocus
    Else
       FraLeitor.Visible = True
       DoEvents
       TxtLeitor.SetFocus
    End If
End Sub
Private Sub TxtLeitor_GotFocus()
    TxtLeitor.SelStart = 0
    TxtLeitor.SelLength = Len(TxtLeitor)
    TxtLeitor.BackColor = &HC0&
End Sub
Private Sub TxtLeitor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLeitor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        ValidarLeitura
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub ValidarLeitura()
    SemConta = False
    If Len(TxtLeitor) <> 0 Then
        Ok = True
        TxtLeitor = UCase(TxtLeitor)
        If Not (Mid(TxtLeitor, 1, 1) <> "<" Or Mid(TxtLeitor, 1, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 10, 1) <> "<" Or Mid(TxtLeitor, 10, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 21, 1) <> ">" Or Mid(TxtLeitor, 21, 1) <> "*") Then Ok = False
        If Not (Right(TxtLeitor, 1) = "Ç" Or Right(TxtLeitor, 1) = ":" Or Right(TxtLeitor, 1) = "*") Then Ok = False
        If Ok = False Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        Chave = Mid(TxtLeitor, 2, 7) + "0" + Mid(TxtLeitor, 26, 6) + "00"
        If Val(Chave) < 1999999999999# Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        '****************************************************************************************************************************
        Especie = "CH"
        Banco = Mid(Chave, 1, 3)
        Agencia = "000" + Mid(Chave, 4, 4)
        Conta = "000" + Mid(Chave, 10, 5)
        Documento = "00" + Mid(TxtLeitor, 14, 6)
        '****************************************************************************************************************************
        SQL = "SELECT Registro FROM CobDoc" + Chr(13)
        SQL = SQL + " WHERE Banco =" + AspTip + Banco + AspTip + Chr(13)
        SQL = SQL + " AND   Agencia =" + AspTip + Agencia + AspTip + Chr(13)
        SQL = SQL + " AND   Documento = " + MSqlStr(Documento) + Chr(13)
        SQL = SQL + " AND   Conta = " + AspTip + Conta + AspTip + Chr(13)
        SQL = SQL + " AND   Especie =" + MSqlStr(Especie)
        Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
        If TblCobDoc.EOF Then
            SQL = "SELECT * FROM CobDoc" + Chr(13)
            SQL = SQL + " WHERE Banco =" + AspTip + Banco + AspTip + Chr(13)
            SQL = SQL + " AND   Agencia =" + AspTip + Agencia + AspTip + Chr(13)
            SQL = SQL + " AND   Documento = " + MSqlStr(Documento) + Chr(13)
            SQL = SQL + " AND   Conta LIKE " + AspTip + "%" + Trim(CStr(Val(Conta))) + "%" + AspTip + Chr(13)
            SQL = SQL + " AND   Especie =" + MSqlStr(Especie) + Chr(13)
            SQL = SQL + " AND   ROWNUM  = 1"
            Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
            If TblCobDoc.EOF Then
                MsgBox "Não Cadastrado !!!", vbCritical, "Atenção !!!"
                TxtLeitor = ""
                TxtLeitor.SetFocus
            Else
                For A = 0 To ListaDocumento.ListCount - 1
                    If ListaDocumento.Selected(A) = True Then
                        RegDoc = Mid(ListaDocumento.List(A), 50, 10)
                        If TblCobDoc("Registro") = RegDoc Then
                           ListaDocumento.Selected(A) = True
                           Set TblCobDoc = Nothing
                           TxtLeitor = ""
                           TxtLeitor.SetFocus
                           Exit Sub
                        End If
                    End If
                Next A
           End If
            MsgBox "Documento Não Localizado na Lista !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
        End If
        Set TblCobDoc = Nothing
    End If
End Sub

Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
End Sub
