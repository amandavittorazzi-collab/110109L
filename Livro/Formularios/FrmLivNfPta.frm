VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivNfPta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Nota Fiscal Paulista"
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
   Icon            =   "FrmLivNfPta.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
         Left            =   10150
         TabIndex        =   26
         Top             =   5800
         Width           =   385
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   5550
         TabIndex        =   24
         Top             =   5800
         Width           =   4530
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4100
         TabIndex        =   9
         Top             =   200
         Width           =   7035
         Begin VB.ListBox ListaUf 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2205
            Left            =   5700
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   450
            Width           =   1000
         End
         Begin VB.ListBox ListaUfSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1425
            Left            =   5700
            Sorted          =   -1  'True
            TabIndex        =   21
            Top             =   3345
            Width           =   1005
         End
         Begin VB.CommandButton CmdNenhumUF 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   6240
            Picture         =   "FrmLivNfPta.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosUF 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   5880
            Picture         =   "FrmLivNfPta.frx":0A94
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2640
            Picture         =   "FrmLivNfPta.frx":0C5E
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3000
            Picture         =   "FrmLivNfPta.frx":0E28
            Style           =   1  'Graphical
            TabIndex        =   13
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
            Left            =   250
            Sorted          =   -1  'True
            TabIndex        =   15
            Top             =   3350
            Width           =   5000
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
            Left            =   250
            Sorted          =   -1  'True
            TabIndex        =   11
            Top             =   450
            Width           =   5000
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "UFs"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5700
            TabIndex        =   16
            Top             =   200
            Width           =   1000
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECION"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5700
            TabIndex        =   20
            Top             =   3100
            Width           =   1000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   250
            TabIndex        =   14
            Top             =   3100
            Width           =   5000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   250
            TabIndex        =   10
            Top             =   200
            Width           =   5000
         End
      End
      Begin VB.Frame Frame2 
         Height          =   5445
         Left            =   400
         TabIndex        =   1
         Top             =   200
         Width           =   3375
         Begin VB.Frame Frame5 
            BorderStyle     =   0  'None
            Height          =   4095
            Left            =   120
            TabIndex        =   2
            Top             =   1290
            Width           =   3195
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Venda por ECFs"
               Enabled         =   0   'False
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   1
               Left            =   300
               TabIndex        =   8
               Top             =   2640
               Width           =   2745
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Venda por Notas Fiscais"
               Height          =   315
               Index           =   0
               Left            =   270
               TabIndex        =   7
               Top             =   1920
               Value           =   1  'Checked
               Width           =   2745
            End
            Begin VB.TextBox TxtInicial 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   120
               MaxLength       =   10
               TabIndex        =   4
               Top             =   950
               Width           =   1200
            End
            Begin VB.TextBox TxtFinal 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1665
               MaxLength       =   10
               TabIndex        =   6
               Top             =   950
               Width           =   1200
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Periodo :"
               Height          =   210
               Left            =   120
               TabIndex        =   3
               Top             =   700
               Width           =   630
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   1420
               TabIndex        =   5
               Top             =   950
               Width           =   120
            End
         End
         Begin VB.Image Image2 
            Height          =   1200
            Left            =   1800
            Picture         =   "FrmLivNfPta.frx":0FF2
            Stretch         =   -1  'True
            Top             =   150
            Width           =   1485
         End
         Begin VB.Image Image1 
            Height          =   1200
            Left            =   60
            Picture         =   "FrmLivNfPta.frx":26AC
            Stretch         =   -1  'True
            Top             =   150
            Width           =   1740
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   330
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   10650
         TabIndex        =   25
         ToolTipText     =   "Sair"
         Top             =   5655
         Width           =   465
         _Version        =   65536
         _ExtentX        =   820
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivNfPta.frx":DFB6
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   405
         TabIndex        =   22
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5655
         Width           =   3375
         _Version        =   65536
         _ExtentX        =   5953
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivNfPta.frx":E2D0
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
         Picture         =   "FrmLivNfPta.frx":E5EA
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4000
         TabIndex        =   23
         Top             =   5805
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmLivNfPta"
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
    EE = TblWorkEmp("Empresa")
    TxtRegInicial = EE + "000001"
    TxtRegFinal = EE + "999999"
    If TxtInicial = "" Then TxtInicial = "01" + Mid(CStr(TblWorkEmp("Data")), 3)
    If TxtFinal = "" Then TxtFinal = CStr(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtRegEcfInicial = EE + "000001"
    TxtRegEcfFinal = EE + "999999"
    '****************************************************************************************************************************
    TxtArquivo = UCase("F:\NfPta\NfPta" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("NfPta" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If TblCons("Codigo") <> TblWorkEmp("Empresa") Then
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        Else
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    ListaUfSelecionado.AddItem ("AC")
    ListaUfSelecionado.AddItem ("AL")
    ListaUfSelecionado.AddItem ("AP")
    ListaUfSelecionado.AddItem ("AM")
    ListaUfSelecionado.AddItem ("BA")
    ListaUfSelecionado.AddItem ("CE")
    ListaUfSelecionado.AddItem ("DF")
    ListaUfSelecionado.AddItem ("ES")
    ListaUfSelecionado.AddItem ("GO")
    ListaUfSelecionado.AddItem ("MA")
    ListaUfSelecionado.AddItem ("MT")
    ListaUfSelecionado.AddItem ("MS")
    ListaUfSelecionado.AddItem ("MG")
    ListaUfSelecionado.AddItem ("PA")
    ListaUfSelecionado.AddItem ("PB")
    ListaUfSelecionado.AddItem ("PR")
    ListaUfSelecionado.AddItem ("PE")
    ListaUfSelecionado.AddItem ("PI")
    ListaUfSelecionado.AddItem ("RN")
    ListaUfSelecionado.AddItem ("RS")
    ListaUfSelecionado.AddItem ("RJ")
    ListaUfSelecionado.AddItem ("RO")
    ListaUfSelecionado.AddItem ("RR")
    ListaUfSelecionado.AddItem ("SC")
    ListaUfSelecionado.AddItem ("SE")
    ListaUfSelecionado.AddItem ("SP")
    ListaUfSelecionado.AddItem ("TO")
    ListaUfSelecionado.AddItem ("FN")
    ListaUfSelecionado.AddItem ("EX")
    ListaUfSelecionado.AddItem ("IM")
    Exit Sub
1000
    Close
    Kill Arq
    Unload Me
End Sub
Private Sub TxtInicial_GotFocus()
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If Len(TxtInicial) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    End If
End Sub
Private Sub TxtFinal_GotFocus()
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
    TxtFinal.BackColor = &H80000016
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If Len(TxtFinal) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    End If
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
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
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
Private Sub ListaUF_DblClick()
    Index = ListaUf.ListIndex
    Lista = ListaUf
    If Lista = "" Then Exit Sub
    ListaUfSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaUf.ListCount - 1
        If ListaUf.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaUf.List(A)
        End If
    Next A
    ListaUf.Clear
    For A = 1 To AA
        ListaUf.AddItem (Cpo(A))
    Next A
    On Error Resume Next
    ListaUf.TopIndex = Index
    ListaUf.ListIndex = Index
    ListaUf.SetFocus
End Sub
Private Sub ListaUFSelecionado_DblClick()
    Lista = ListaUfSelecionado
    If Lista = "" Then Exit Sub
    ListaUf.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaUfSelecionado.ListCount - 1
        If ListaUfSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaUfSelecionado.List(A)
        End If
    Next A
    ListaUfSelecionado.Clear
    For A = 1 To AA
        ListaUfSelecionado.AddItem (Cpo(A))
    Next A
    ListaUfSelecionado.SetFocus
End Sub
Private Sub CmdTodosUF_Click()
    For A = 0 To ListaUf.ListCount - 1
        ListaUfSelecionado.AddItem (ListaUf.List(A))
    Next A
    ListaUf.Clear
    ListaUfSelecionado.SetFocus
End Sub
Private Sub CmdNenhumUF_Click()
    For A = 0 To ListaUfSelecionado.ListCount - 1
        ListaUf.AddItem (ListaUfSelecionado.List(A))
    Next A
    ListaUfSelecionado.Clear
    ListaUf.SetFocus
End Sub
Private Sub CmdImpOk_Click()
     If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
     If TxtInicial = "" Then TxtInicial.SetFocus: Exit Sub
     If TxtFinal = "" Then TxtFinal.SetFocus: Exit Sub
     If ListaEmpresaSelecionado.ListCount = 0 Then ListaEmpresa.SetFocus: Exit Sub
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
     Open TxtArquivo For Output As #1
     If ChkTipo(0).Value = 1 Then
         '************************************************************************************************************************
         '***************************************** REGISTRO 10 ******************************************************************
         '************************************************************************************************************************
         Me.Caption = "Processando : REGISTRO 10 "
         '************************************************************************************************************************
         Print #1, "10"; "|";                                                                                                     'TIPO
         Print #1, "1,00"; "|";                                                                                                   'LAYOUT
         MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
         Print #1, MascRet; "|";                                                                                                  'CNPJCPF
         Print #1, TxtInicial; "|";                                                                                               'INICIO
         Print #1, TxtFinal                                                                                                       'TERMINO
         Me.Caption = "Processando : REGISTRO 20/30/40/50/60 ... "
         '************************************************************************************************************************
         SQL = " SELECT " + Chr(13)
         SQL = SQL + " V.Registro AS Registro ," + Chr(13)
         SQL = SQL + " L.Nome AS CfopNome," + Chr(13)
         SQL = SQL + " V.Nota AS Nota," + Chr(13)
         SQL = SQL + " V.DataPedido AS Data ," + Chr(13)
         SQL = SQL + " V.Cfop AS Cfop," + Chr(13)
         SQL = SQL + " C.FisJur AS FisJur," + Chr(13)
         SQL = SQL + " C.CnpjCpf AS CnpjCpf," + Chr(13)
         SQL = SQL + " C.NomeFat AS NomeFat," + Chr(13)
         SQL = SQL + " C.Endereco AS Endereco," + Chr(13)
         SQL = SQL + " C.Numero AS Numero," + Chr(13)
         SQL = SQL + " C.Bairro AS Bairro," + Chr(13)
         SQL = SQL + " E.Nome AS Cidade," + Chr(13)
         SQL = SQL + " E.UF AS UF," + Chr(13)
         SQL = SQL + " C.CEP," + Chr(13)
         SQL = SQL + " C.Fone1 AS Fone," + Chr(13)
         SQL = SQL + " V.BaseIcms AS BaseIcms ," + Chr(13)
         SQL = SQL + " V.Icms AS Icms ," + Chr(13)
         SQL = SQL + " V.IcmsSt AS IcmsSt ," + Chr(13)
         SQL = SQL + " V.ValorTotal AS ValorTotal ," + Chr(13)
         SQL = SQL + " V.Frete AS Frete ," + Chr(13)
         SQL = SQL + " V.SegFrete AS SegFrete ," + Chr(13)
         SQL = SQL + " V.Desconto + V.OutroSDescontos AS Desconto ," + Chr(13)
         SQL = SQL + " V.Ipi AS Ipi ," + Chr(13)
         SQL = SQL + " V.DespAces AS DespAces ," + Chr(13)
         SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
         SQL = SQL + " FROM VendaPedido V,LivCfop L," + TabelaDestinatario + " C,Cep E" + Chr(13)
         SQL = SQL + " WHERE V.Cfop = L.Codigo " + Chr(13)
         SQL = SQL + " AND   V.Destinatario = C.Codigo " + Chr(13)
         SQL = SQL + " AND   C.Cep = E.Codigo " + Chr(13)
         SQL = SQL + " AND   V.DataPedido BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
         SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
         SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
         SQL = SQL + " AND   V.Cfop  NOT IN(" + MSqlStr("1352") + "," + MSqlStr("2352") + ")" + Chr(13)
         SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
         SQL = SQL + " AND   V.IcmsSt = " + MSqlNum("0") + Chr(13)
         SQL = SQL + " AND   V.Cfop <> " + MSqlStr("0000") + Chr(13)
         SQL = SQL + " AND   NVL(V.Nota,'000000') <> " + MSqlStr("000000") + Chr(13)
         SQL = SQL + " ORDER BY V.DataPedido,V.Nota,V.Registro"
         '************************************************************************************************************************
         Termometro.Visible = True
         Termometro.Min = 0
         Termometro.Value = 0
         Termometro.Max = PSqlCount(SQL)
         '************************************************************************************************************************
         Reg20 = 0
         Reg30 = 0
         Reg40 = 0
         Reg50 = 0
         Reg60 = 0
         '************************************************************************************************************************
         Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
         If Not (TblConsVendaPedido.EOF) Then
             TblConsVendaPedido.MoveFirst
             Dat = ""
             While Not (TblConsVendaPedido.EOF)
                 '****************************************************************************************************************
                 Termometro.Value = Termometro.Value + 1: DoEvents
                 DoEvents
                 '****************************************************************************************************************
                 If Dat <> TblConsVendaPedido("Data") Then
                     If Dat <> TblConsVendaPedido("Data") Then
                         Hrs = 8 * 60 + 60 * Rnd(100)
                         Dat = TblConsVendaPedido("Data")
                     End If
                 End If
                 '****************************************************************************************************************
                 '********************************* REGISTRO 20 ******************************************************************
                 '****************************************************************************************************************
                 Print #1, "20"; "|";                                                                                             'TIPO
                 Print #1, "I"; "|";                                                                                              'INCLUSÃO
                 Print #1, "|";                                                                                                   'JUSTIFICATICA EM BRANCO
'                 Print #1, TblConsVendaPedido("CfopNome"); "|";                                                                   'DESCRICAO DA NATUREZA
                 Print #1, Left(TblConsVendaPedido("CfopNome"), 60); "|";                                                                  'DESCRICAO DA NATUREZA
                 Print #1, "0"; "|";                                                                                              'SERIE 0 P/UNICA
                 Print #1, TblConsVendaPedido("Nota"); "|";                                                                       'N.NOTA
                 Print #1, Format(TblConsVendaPedido("Data"), "DD/MM/YYYY"); " ";                                                 'DATA
                 Print #1, Trim(MHorHrs(Hrs + 600 / Termometro.Max * Termometro.Value)); ":00"; "|";                              'HORA
                 Print #1, Format(TblConsVendaPedido("Data"), "DD/MM/YYYY"); " ";                                                 'DATA
                 Print #1, Trim(MHorHrs(Hrs + 600 / Termometro.Max * Termometro.Value)); ":00"; "|";                              'HORA
                 Print #1, "1"; "|";                                                                                              'NOTA FISCAL DE SAIDA 1
                 Print #1, TblConsVendaPedido("Cfop"); "|";                                                                       'CFOP
                 Print #1, "|";                                                                                                   'INSCR.ESTADUAL
                 Print #1, "|";                                                                                                   'INSCR.MUNICIPAL
                 If TblConsVendaPedido("FisJur") = "F" Then
                    Print #1, Right(MFormat(TblConsVendaPedido("CnpjCpf"), "{##############}"), 11); "|";                         'CNPJCPF DESTINATARIO
                 Else
                    Print #1, MFormat(TblConsVendaPedido("CnpjCpf"), "{##############}"); "|";                                    'CNPJCPF DESTINATARIO
                 End If
                 Print #1, Left(TblConsVendaPedido("NomeFat"), 60); "|";                                                          'NOME DESTINATARIO
                 Print #1, Left(TblConsVendaPedido("Endereco") + " ", 60); "|";                                                   'ENDERECO
                 Print #1, Left(TblConsVendaPedido("Numero") + " ", 60); "|";                                                     'NUMERO
                 Print #1, "|";                                                                                                   'COMPLEMENTO
                 Print #1, Left(TblConsVendaPedido("Bairro") + " ", 60); "|";                                                     'BAIRRO
                 Print #1, Left(TblConsVendaPedido("Cidade") + " ", 60); "|";                                                     'CIDADE
                 Print #1, TblConsVendaPedido("Uf"); "|";                                                                         'UF
                 Print #1, TblConsVendaPedido("Cep"); "|";                                                                        'CEP
                 Print #1, "BRASIL"; "|";                                                                                         'PAÍS
                 Print #1, Trim(MFormat(TblConsVendaPedido("Fone"), "{##########}")); "|";                                        'FONE
                 Print #1, "|"                                                                                                    'INSCR.ESTADUAL
                 '****************************************************************************************************************
                 Reg20 = Reg20 + 1
                 '****************************************************************************************************************
                 '********************************* REGISTRO 30 ******************************************************************
                 '****************************************************************************************************************
                 SQL = " SELECT " + Chr(13)
                 SQL = SQL + " I.Produto AS Produto ," + Chr(13)
                 SQL = SQL + " I.Nome AS ProdutoNome ," + Chr(13)
                 SQL = SQL + " P.Dip  AS Ncm ," + Chr(13)
                 SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
                 SQL = SQL + " I.Quantidade AS Quantidade," + Chr(13)
                 SQL = SQL + " I.Unitario AS Unitario," + Chr(13)
                 SQL = SQL + " I.Total AS Total," + Chr(13)
                 SQL = SQL + " P.Situacao AS Situacao," + Chr(13)
                 SQL = SQL + " L.Tipo AS Tipo," + Chr(13)
                 SQL = SQL + " I.Icms AS AliquotaIcms," + Chr(13)
                 SQL = SQL + " I.Ipi AS AliquotaIpi," + Chr(13)
                 SQL = SQL + " I.BaseIpi * I.Ipi / 100 AS ValorIpi" + Chr(13)
                 SQL = SQL + " FROM VendaPedidoItem I,CadProduto P,LivSTributaria L" + Chr(13)
                 SQL = SQL + " WHERE I.Produto  = P.Codigo" + Chr(13)
                 SQL = SQL + " AND   P.Situacao  = L.Codigo" + Chr(13)
                 SQL = SQL + " AND   I.Registro = " + MSqlStr(TblConsVendaPedido("Registro")) + Chr(13)
                 SQL = SQL + " ORDER BY I.Produto"
                 Set TblConsVendaPedidoItem = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsVendaPedidoItem.EOF) Then
                     TblConsVendaPedidoItem.MoveFirst
                     Total = 0: TotalST = 0
                     While Not (TblConsVendaPedidoItem.EOF)
                         '********************************************************************************************************
                         '************************* REGISTRO 30 ******************************************************************
                         '********************************************************************************************************
                         Print #1, "30"; "|";                                                                                     'TIPO
                         Print #1, TblConsVendaPedidoItem("Produto"); "|";                                                        'COD.PRODUTO
                         Print #1, TblConsVendaPedidoItem("ProdutoNome"); "|";                                                    'NOME PRODUTO
                         Print #1, TblConsVendaPedidoItem("Ncm"); "|";                                                            'NCM
                         Print #1, TblConsVendaPedidoItem("Unidade"); "|";                                                        'UNIDADE
                         Print #1, Trim(MFormat(TblConsVendaPedidoItem("Quantidade"), "#######,####")); "|";                      'QUANTIDADE
                         VrUnitario = 0
                         If IntegracaoTerceiros = True Then
                            VrUnitario = MNull(TblConsVendaPedidoItem("Total")) / MNull(TblConsVendaPedidoItem("Quantidade"))
                            Print #1, Trim(MFormat(VrUnitario, "###########,####")); "|";                    'UNITARIO
                         Else
                            Print #1, Trim(MFormat(TblConsVendaPedidoItem("Unitario"), "###########,####")); "|";                    'UNITARIO
                         End If
                         Print #1, Trim(MFormat(TblConsVendaPedidoItem("Total"), "############,##")); "|";                        'TOTAL
                         Print #1, TblConsVendaPedidoItem("Situacao"); "|";                                                       'SITUACAO TRIB
                         Print #1, Trim(MFormat(TblConsVendaPedidoItem("AliquotaIcms"), "##,##")); "|";                           'ALIQUOTAICMS
                         Print #1, Trim(MFormat(TblConsVendaPedidoItem("AliquotaIpi"), "##,##")); "|";                            'ALIQUOTAIPI
                         Print #1, Trim(MFormat(TblConsVendaPedidoItem("ValorIpi"), "############,##"))                           'VALORIPI
                         '********************************************************************************************************
                         Total = Total + Trim(MFormat(TblConsVendaPedidoItem("Total"), "############,##"))
                         If TblConsVendaPedidoItem("Tipo") = "ST" Then
                            TotalST = TotalST + Trim(MFormat(TblConsVendaPedidoItem("Total"), "############,##"))
                         End If
                         '********************************************************************************************************
                         Reg30 = Reg30 + 1
                         '********************************************************************************************************
                         TblConsVendaPedidoItem.MoveNext
                     Wend
                 End If
                 Set TblConsVendaPedidoItem = Nothing
                 '****************************************************************************************************************
                 '********************************* REGISTRO 40 ******************************************************************
                 '****************************************************************************************************************
                 TotalProduto = Total
                 Total = Total + MVal(MFormat(TblConsVendaPedido("SegFrete"), "##########,##"))
                 Total = Total + MVal(MFormat(TblConsVendaPedido("Ipi"), "##########,##"))
                 Total = Total + MVal(MFormat(TblConsVendaPedido("DespAces"), "##########,##"))
                 Total = Total - MVal(MFormat(TblConsVendaPedido("Desconto"), "##########,##"))
                 '****************************************************************************************************************
                 Print #1, "40"; "|";                                                                                             'TIPO
                 Print #1, Trim(MFormat(TblConsVendaPedido("BaseIcms"), "############,##")); "|";                                 'BASEICMS
                 Print #1, Trim(MFormat(TblConsVendaPedido("Icms"), "############,##")); "|";                                     'ICMS
                 Print #1, Trim(MFormat(TotalST, "############,##")); "|";                                                        'BASEICMSST
                 Print #1, Trim(MFormat(TblConsVendaPedido("IcmsSt"), "############,##")); "|";                                   'ICMSST
                 Print #1, Trim(MFormat(TotalProduto, "############,##")); "|";                                                   'VALORTOTAL
                 Print #1, Trim(MFormat(TblConsVendaPedido("SegFrete"), "############,##")); "|";                                 'FRETE
                 Print #1, Trim(MFormat(0, "############,##")); "|";                                                              'SEGURO
                 Print #1, Trim(MFormat(TblConsVendaPedido("Desconto"), "############,##")); "|";                                 'DESCONTO
                 Print #1, Trim(MFormat(TblConsVendaPedido("Ipi"), "############,##")); "|";                                      'IPI
                 Print #1, Trim(MFormat(TblConsVendaPedido("DespAces"), "############,##")); "|";                                 'DESPACES
                 '****************************************************************************************************************
                 Print #1, Trim(MFormat(Total, "############,##")); "|";                                                          'VALORCONTABIL
                 Print #1, "|";                                                                                                   'VR.SERVIÇOS
                 Print #1, "|";                                                                                                   'ALIQUOTA ISS
                 Print #1, ""                                                                                                     'VR.DO ISS
                 '****************************************************************************************************************
                 Reg40 = Reg40 + 1
                 '****************************************************************************************************************
                 '********************************* REGISTRO 50 ******************************************************************
                 '****************************************************************************************************************
                 Print #1, "50"; "|";                                                                                             'TIPO
                 Print #1, Trim(MFormat(TblConsVendaPedido("Frete") - 1, "#")); "|";                                              'MODALIDADE DO FRETE
                 Print #1, "|";                                                                                                   'CNPJCPF
                 Print #1, "|";                                                                                                   'RAZAO SOCIAL
                 Print #1, "|";                                                                                                   'I.EST
                 Print #1, "|";                                                                                                   'ENDEREÇO
                 Print #1, "|";                                                                                                   'CIDADE
                 Print #1, "|";                                                                                                   'UF
                 Print #1, "|";                                                                                                   'PLACA
                 Print #1, "|";                                                                                                   'UF PLACA
                 Print #1, "|";                                                                                                   'VOLUMES
                 Print #1, "|";                                                                                                   'ESPECIE
                 Print #1, "|";                                                                                                   'MARCA
                 Print #1, "|";                                                                                                   'NUMERAÇÃO VOLS
                 Print #1, "|";                                                                                                   'PESO LIQUIDO
                 Print #1, "|"                                                                                                    'PESO BRUTO
                 '****************************************************************************************************************
                 Reg50 = Reg50 + 1
                 '****************************************************************************************************************
                 '********************************* REGISTRO 60 ******************************************************************
                 '****************************************************************************************************************
                 Print #1, "60"; "|";                                                                                             'TIPO
                 Print #1, "|";                                                                                                   'DADOS DA FATURA
                 Print #1, "|";                                                                                                   'INFORMAÇÕES ADICIONAL
                 Print #1, "|"                                                                                                    'INFORMAÇÕES COMPLEMENTARES
                 '****************************************************************************************************************
                 Reg60 = Reg60 + 1
                 '****************************************************************************************************************
                 TblConsVendaPedido.MoveNext
             Wend
             Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
         End If
     End If
     '****************************************************************************************************************************
     '********************************************* REGISTRO 90 ******************************************************************
     '****************************************************************************************************************************
     Print #1, "90"; "|";                                                                                                         'TIPO
     Print #1, MFormat(Reg20, "#####"); "|";                                                                                      'QTD.REG 20
     Print #1, MFormat(Reg30, "#####"); "|";                                                                                      'QTD.REG 30
     Print #1, MFormat(Reg40, "#####"); "|";                                                                                      'QTD.REG 40
     Print #1, MFormat(Reg50, "#####"); "|";                                                                                      'QTD.REG 50
     Print #1, MFormat(Reg60, "#####")                                                                                            'QTD.REG 60
     '****************************************************************************************************************************
     Me.Caption = "Processando : GRAVANDO " + Arq
     '****************************************************************************************************************************
     Close
     Screen.MousePointer = 0
     Me.Caption = Titulo
     RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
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
