VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmSicTiraTeimaTx 
   Caption         =   "Gerador de Arquivo para o Tira Teima"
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
   Icon            =   "FrmSicTiraTeimaTx.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6350
      Left            =   50
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin Threed.SSFrame FraImprimir 
         Height          =   6135
         Left            =   50
         TabIndex        =   1
         Top             =   150
         Width           =   11310
         _Version        =   65536
         _ExtentX        =   19950
         _ExtentY        =   10821
         _StockProps     =   14
         ForeColor       =   -2147483630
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
         Begin VB.Frame Frame2 
            Height          =   800
            Left            =   120
            TabIndex        =   7
            Top             =   300
            Width           =   11055
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   2
               Left            =   2600
               TabIndex        =   8
               Top             =   200
               Width           =   1290
               _Version        =   65536
               _ExtentX        =   2275
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "Sweda Old"
               ForeColor       =   -2147483630
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   1
               Left            =   300
               TabIndex        =   9
               Top             =   500
               Width           =   690
               _Version        =   65536
               _ExtentX        =   1217
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "KMC"
               ForeColor       =   -2147483630
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Value           =   -1  'True
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   0
               Left            =   300
               TabIndex        =   10
               Top             =   200
               Width           =   810
               _Version        =   65536
               _ExtentX        =   1429
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "Linner"
               ForeColor       =   -2147483630
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Enabled         =   0   'False
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   3
               Left            =   2600
               TabIndex        =   11
               Top             =   500
               Width           =   1590
               _Version        =   65536
               _ExtentX        =   2805
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "Sweda New"
               ForeColor       =   -2147483630
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
         End
         Begin VB.TextBox TxtArqProd 
            Height          =   315
            Left            =   6100
            TabIndex        =   4
            Top             =   2700
            Width           =   5000
         End
         Begin VB.CommandButton CmdImpOK 
            Caption         =   "&OK"
            Height          =   800
            Left            =   960
            Picture         =   "FrmSicTiraTeimaTx.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   5100
            Width           =   4500
         End
         Begin VB.TextBox TxtArqProdParc 
            Height          =   285
            Left            =   6100
            TabIndex        =   2
            Top             =   2700
            Width           =   5000
         End
         Begin VB.CommandButton CmdImpCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   6100
            Picture         =   "FrmSicTiraTeimaTx.frx":0E54
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   5100
            Width           =   4500
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   5610
            Top             =   5520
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
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   6100
            Top             =   3360
            Width           =   5000
            _ExtentX        =   8811
            _ExtentY        =   450
            ForeColor       =   -2147483639
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "FrmSicTiraTeimaTx.frx":13DE
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Label LblArqProdParc 
            AutoSize        =   -1  'True
            Caption         =   "Caminho do Arquivo :"
            Height          =   210
            Left            =   6100
            TabIndex        =   3
            Top             =   2505
            Width           =   1545
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3210
            Left            =   1410
            Picture         =   "FrmSicTiraTeimaTx.frx":13FA
            Stretch         =   -1  'True
            Top             =   1650
            Width           =   3120
         End
      End
   End
End
Attribute VB_Name = "FrmSicTiraTeimaTx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RelRpt(16) As String
Dim RelTitulo(16) As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    On Error Resume Next
    '****************************************************************************************************************************
    FraSetor.Top = 1800
    FraSetor.Left = 90
    '****************************************************************************************************************************
    On Error Resume Next
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqProd = UCase(WW)
    Close 1
    '****************************************************************************************************************************
    If CDate(TblWorkEmp("Data")) < CDate(Date) Or CDate(TblWorkEmp("Data")) > CDate(Date) + 1 Then
        Me.Hide
        DoEvents
        MsgBox "Selecione Data do Sistema entre " + Format(CDate(Date), "DD/MM/YYYY") + " e " + Format(CDate(Date) + 1, "DD/MM/YYYY") + "...", vbCritical, "Atenção !!!  Data Inválida"
        FrmMnuWorkEmp.Show
        Unload Me
        Exit Sub
    End If
    If EmpresaFixa <> 0 Then ChkTodos.Enabled = False
End Sub
Private Sub TxtArqProd_GotFocus()
    TxtArqProd.SelStart = 0
    TxtArqProd.SelLength = Len(TxtArqProd)
    TxtArqProd.BackColor = &H80000016
End Sub
Private Sub TxtArqProd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqProd_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqProd_LostFocus()
    TxtArqProd.BackColor = &H80000005
    If Right(TxtArqProd, 1) = "\" Then TxtArqProd = Left(TxtArqProd, Len(TxtArqProd) - 1)
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqProd
    Close 1
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If TxtArqProd = "" Then TxtArqProd.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " P.Ean AS Ean," + Chr(13)
    SQL = SQL + " P.Ean13 AS Ean13," + Chr(13)
    SQL = SQL + " P.NomeReduzido AS NomeReduzido"
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProduto P, " + Chr(13)
    SQL = SQL + " CadProdutoDepartamento D" + Chr(13)
    SQL = SQL + " WHERE P.Departamento = D.Codigo " + Chr(13)
    SQL = SQL + " AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    SQL = SQL + " ORDER BY P.Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = MMsn("Gerando " + TxtArqProd + "...", 4)
    DoEvents
    '************************************************************************************************************************
    Open TxtArqProd For Output As #1
    '************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Praticado = VerificarPrecoVenda(TblCons("Codigo"), TblWorkEmp("Empresa"), TblWorkEmp("Data"))
        '************************************************************************************************************
        If OptMarca(1).Value = True Then
            If MVal(TblCons("Ean")) <> 0 Then
                Print #1, TblCons("Ean");
                Print #1, "|";
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(13), 13);
                Print #1, "|";
                Print #1, MFormat(Praticado, "999999#,##");
                Print #1, "|"
            End If
            If MVal(TblCons("Ean13")) <> 0 Then
                Print #1, TblCons("Ean13");
                Print #1, "|";
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(13), 13);
                Print #1, "|";
                Print #1, MFormat(Praticado, "999999#,##");
                Print #1, "|"
            End If
        End If
        '************************************************************************************************************************
        If OptMarca(2).Value = True Then
            If MVal(TblCons("Ean")) <> 0 Then
                Print #1, TblCons("Ean");
                Print #1, " ";
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(20), 20);
                Print #1, Space(4);
                Print #1, MFormat(Praticado * 100, "########")
            End If
            If MVal(TblCons("Ean13")) <> 0 Then
                Print #1, TblCons("Ean13");
                Print #1, " ";
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(20), 20);
                Print #1, Space(4);
                Print #1, MFormat(Praticado * 100, "########")
            End If
        End If
        If OptMarca(3).Value = True Then
            If MVal(TblCons("Ean")) <> 0 Then
                Print #1, TblCons("Ean");
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(20), 20);
                Print #1, Space(5);
                Print #1, MFormat(Praticado * 1000, "########")
            End If
            If MVal(TblCons("Ean13")) <> 0 Then
                Print #1, TblCons("Ean13");
                Print #1, Left(MChrDos(TblCons("NomeReduzido"), True) + Space(20), 20);
                Print #1, Space(5);
                Print #1, MFormat(Praticado * 1000, "########")
            End If
        End If
        TblCons.MoveNext
     Wend
    Set TblCons = Nothing
    '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Close
    Termometro.Visible = False
    Me.Caption = Titulo
    DoEvents
    Me.Hide
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
    '****************************************************************************************************************************
    Unload Me
    Exit Sub
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
