VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmSicPdvTx 
   Caption         =   "Gerador de Arquivo para Pdv - ECF"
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
   Icon            =   "FrmSicPdvTx.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
         Left            =   30
         TabIndex        =   1
         Top             =   60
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
         Begin VB.Frame FraCarga 
            Height          =   885
            Left            =   3780
            TabIndex        =   24
            Top             =   3360
            Visible         =   0   'False
            Width           =   3495
            Begin VB.TextBox TxtPdv 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3030
               TabIndex        =   28
               Text            =   "99"
               Top             =   510
               Visible         =   0   'False
               Width           =   375
            End
            Begin VB.OptionButton OptCarga 
               Caption         =   "Carga para um Pdv Específico"
               Height          =   225
               Index           =   3
               Left            =   30
               TabIndex        =   27
               Top             =   600
               Width           =   3000
            End
            Begin VB.OptionButton OptCarga 
               Caption         =   "Carga Somente para o Concentrador"
               Height          =   225
               Index           =   2
               Left            =   30
               TabIndex        =   26
               Top             =   390
               Width           =   2950
            End
            Begin VB.OptionButton OptCarga 
               Caption         =   "Carga para Todos os Pdvs"
               Height          =   225
               Index           =   1
               Left            =   30
               TabIndex        =   25
               Top             =   180
               Value           =   -1  'True
               Width           =   3000
            End
            Begin VB.Label LblPdv 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackColor       =   &H80000002&
               Caption         =   "PDV"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000F&
               Height          =   210
               Left            =   3045
               TabIndex        =   29
               Top             =   330
               Visible         =   0   'False
               Width           =   345
            End
         End
         Begin VB.TextBox TxtArqVasilhame 
            Height          =   315
            Left            =   6000
            TabIndex        =   18
            Top             =   3990
            Width           =   5000
         End
         Begin VB.TextBox TxtArqProd 
            Height          =   315
            Left            =   6000
            TabIndex        =   14
            Top             =   2190
            Width           =   5000
         End
         Begin VB.CommandButton CmdImpOK 
            Caption         =   "&OK"
            Height          =   700
            Left            =   390
            Picture         =   "FrmSicPdvTx.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   5300
            Width           =   4500
         End
         Begin VB.TextBox TxtArqKit 
            Height          =   315
            Left            =   6000
            TabIndex        =   16
            Top             =   3120
            Width           =   5000
         End
         Begin Threed.SSFrame FraOpcao 
            Height          =   495
            Left            =   90
            TabIndex        =   8
            Top             =   1290
            Width           =   11115
            _Version        =   65536
            _ExtentX        =   19606
            _ExtentY        =   873
            _StockProps     =   14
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
            Begin VB.CheckBox ChkMix 
               Caption         =   "Somente o Mix"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4470
               TabIndex        =   23
               Top             =   210
               Value           =   1  'Checked
               Width           =   1785
            End
         End
         Begin VB.CommandButton CmdImpCancel 
            Caption         =   "&Cancelar"
            Height          =   700
            Left            =   6510
            Picture         =   "FrmSicPdvTx.frx":0E54
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   5300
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
         Begin Threed.SSFrame FraRelatorio 
            Height          =   1100
            Left            =   90
            TabIndex        =   2
            ToolTipText     =   "Duplo click para trocar nomes"
            Top             =   150
            Width           =   11145
            _Version        =   65536
            _ExtentX        =   19659
            _ExtentY        =   1940
            _StockProps     =   14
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
            Begin VB.Frame FraSelecao 
               Height          =   855
               Left            =   8000
               TabIndex        =   9
               Top             =   150
               Width           =   3100
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Vasilhames"
                  Height          =   225
                  Index           =   2
                  Left            =   200
                  TabIndex        =   12
                  Top             =   570
                  Value           =   1  'Checked
                  Width           =   1605
               End
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Kits"
                  Height          =   225
                  Index           =   1
                  Left            =   200
                  TabIndex        =   11
                  Top             =   360
                  Value           =   1  'Checked
                  Width           =   1605
               End
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Produtos"
                  Height          =   255
                  Index           =   0
                  Left            =   200
                  TabIndex        =   10
                  Top             =   150
                  Value           =   1  'Checked
                  Width           =   1605
               End
            End
            Begin VB.Frame Frame2 
               Height          =   800
               Left            =   50
               TabIndex        =   3
               Top             =   150
               Width           =   4545
               Begin Threed.SSOption OptMarca 
                  Height          =   195
                  Index           =   2
                  Left            =   195
                  TabIndex        =   6
                  Top             =   450
                  Width           =   1500
                  _Version        =   65536
                  _ExtentX        =   2646
                  _ExtentY        =   353
                  _StockProps     =   78
                  Caption         =   "GZ Sistemas"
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
                  Index           =   0
                  Left            =   195
                  TabIndex        =   4
                  Top             =   200
                  Width           =   1500
                  _Version        =   65536
                  _ExtentX        =   2646
                  _ExtentY        =   353
                  _StockProps     =   78
                  Caption         =   "Simus - BR 500"
                  ForeColor       =   255
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin Threed.SSOption OptMarca 
                  Height          =   195
                  Index           =   1
                  Left            =   2580
                  TabIndex        =   5
                  Top             =   180
                  Width           =   1890
                  _Version        =   65536
                  _ExtentX        =   3334
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Tecnix/Betasys - Plu"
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
                  Index           =   3
                  Left            =   2580
                  TabIndex        =   7
                  Top             =   450
                  Width           =   1800
                  _Version        =   65536
                  _ExtentX        =   3175
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Simus - e_conect"
                  ForeColor       =   8388736
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   -1  'True
                     Strikethrough   =   0   'False
                  EndProperty
               End
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "PB/FUNCTION"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   5700
               TabIndex        =   22
               Top             =   360
               Width           =   1050
            End
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   6000
            Top             =   4710
            Visible         =   0   'False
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
            Picture         =   "FrmSicPdvTx.frx":13DE
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Image Image_Br500 
            BorderStyle     =   1  'Fixed Single
            Height          =   2310
            Left            =   7320
            Picture         =   "FrmSicPdvTx.frx":13FA
            Stretch         =   -1  'True
            Top             =   1950
            Visible         =   0   'False
            Width           =   2430
         End
         Begin VB.Image Image_Econect 
            BorderStyle     =   1  'Fixed Single
            Height          =   2310
            Left            =   7320
            Picture         =   "FrmSicPdvTx.frx":7DE0
            Stretch         =   -1  'True
            Top             =   1950
            Visible         =   0   'False
            Width           =   2430
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "ATENÇÃO SÓ IRÁ PARA O PDV OS PRODUTOS COM MIX PARA A EMPRESA E QUE NÃO PERTENCEM AO SETOR DE ALMOXARIFADO"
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
            Height          =   735
            Left            =   360
            TabIndex        =   21
            Top             =   4440
            Width           =   4455
         End
         Begin VB.Label LblVasilhame 
            AutoSize        =   -1  'True
            Caption         =   "Caminho e Nome do Arquivo de Vasilhames :"
            Height          =   210
            Left            =   6000
            TabIndex        =   17
            Top             =   3780
            Width           =   3240
         End
         Begin VB.Label LblArqProd 
            AutoSize        =   -1  'True
            Caption         =   "Caminho e Nome do Arquivo Produtos para as Ecfs :"
            Height          =   210
            Left            =   6000
            TabIndex        =   13
            Top             =   1995
            Width           =   3795
         End
         Begin VB.Label LblArqKit 
            AutoSize        =   -1  'True
            Caption         =   "Caminho e Nome do Arquivo Kits :"
            Height          =   210
            Left            =   6000
            TabIndex        =   15
            Top             =   2910
            Width           =   2445
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2310
            Left            =   1260
            Picture         =   "FrmSicPdvTx.frx":BD86
            Stretch         =   -1  'True
            Top             =   1920
            Width           =   2430
         End
      End
   End
End
Attribute VB_Name = "FrmSicPdvTx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RelRpt(16) As String
Dim RelTitulo(16) As String
Dim Cancelar As Boolean
Dim Dba As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    On Error Resume Next
    '************************************************************************************************************************
    FraSetor.Top = 1800
    FraSetor.Left = 90
    '************************************************************************************************************************
    TxtDataAnalise = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    On Error Resume Next
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqProd = UCase(WW)
    Line Input #1, WW
    TxtArqKit = UCase(WW)
    Line Input #1, WW
    TxtArqVasilhame = UCase(WW)
    Close 1
    '************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    If InStr(Nome, "(ADM)") <> 0 Then Dba = True
    If Dba = False Then
        TxtArqProd.Locked = True
        TxtArqKit.Locked = True
        TxtArqVasilhame.Locked = True
    End If
    '************************************************************************************************************************
    If CDate(TblWorkEmp("Data")) < CDate(Date) Or CDate(TblWorkEmp("Data")) > CDate(Date) + 1 Then
        Me.Hide
        DoEvents
        MsgBox "Selecione Data do Sistema entre " + Format(CDate(Date), "DD/MM/YYYY") + " e " + Format(CDate(Date) + 1, "DD/MM/YYYY") + "...", vbCritical, "Atenção !!!  Data Inválida"
        FrmMnuWorkEmp.Show
        '********************************************************************************************************************
        SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        Unload Me
        Exit Sub
    End If
    '************************************************************************************************************************
    If EmpresaFixa <> 0 Then ChkTodos.Enabled = False
    '************************************************************************************************************************
    ChkMix.Value = 0
    If TblWorkEmp("Empresa") >= "36" And TblWorkEmp("Empresa") <= "45" Then
        ChkMix.Value = 1
    End If
    '************************************************************************************************************************
    SQL = "INSERT INTO CargaPdvBalUso (Usuario,Empresa) VALUES (" + MSqlStr(UsuarioOracle) + "," + MSqlStr(EmpresaFixa) + ")"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
     Me.Show: DoEvents
     '***********************************************************************************************************************
     '********************************************* DEPARTAMENTO ************************************************************
     '***********************************************************************************************************************
     Screen.MousePointer = vbHourglass
     SQL = " SELECT Produto,Codigo " + Chr(13)
     SQL = SQL + " FROM CadProdutoDeptoHis" + Chr(13)
     SQL = SQL + " WHERE (Produto ,Inicio) IN (SELECT Produto,MAX(Inicio) FROM CadProdutoDeptoHis WHERE Inicio  <= SYSDATE GROUP BY Produto)" + Chr(13)
     SQL = SQL + " MINUS" + Chr(13)
     SQL = SQL + " SELECT Codigo,Departamento FROM CadProduto" + Chr(13)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         Reg = 0
         While Not (TblCons.EOF)
             SQL = "UPDATE CadProduto SET Departamento = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
             AbreTabela.SqlSELECT (SQL)
             Reg = Reg + 1
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0

End Sub

Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    If Index = 2 Then ChkArquivo(1).Enabled = True
    Image_Br500.Visible = False
    Image_Econect.Visible = False
    If Index = 0 Then
        LblArqProd.Visible = False
        TxtArqProd.Visible = False
        LblArqKit.Visible = False
        TxtArqKit.Visible = False
        LblVasilhame.Visible = False
        TxtArqVasilhame.Visible = False
        FraSelecao.Visible = False
        Image_Br500.Visible = True
        FraCarga.Visible = False
    End If
    If Index = 1 Or Index = 2 Then
        LblArqProd.Visible = True
        TxtArqProd.Visible = True
        LblArqKit.Visible = True
        TxtArqKit.Visible = True
        LblVasilhame.Visible = True
        TxtArqVasilhame.Visible = True
        FraSelecao.Visible = True
        Image_Econect.Visible = False
        FraCarga.Visible = False
    End If
    If Index = 3 Then
        LblArqProd.Visible = False
        TxtArqProd.Visible = False
        LblArqKit.Visible = False
        TxtArqKit.Visible = False
        LblVasilhame.Visible = False
        TxtArqVasilhame.Visible = False
        FraSelecao.Visible = False
        Image_Econect.Visible = True
        FraCarga.Visible = True
    End If
End Sub
Private Sub OptCarga_Click(Index As Integer)
    If Index = 3 Then
       LblPdv.Visible = True
       TxtPdv.Visible = True
       TxtPdv = "01"
       TxtPdv.SetFocus
    Else
       LblPdv.Visible = False
       TxtPdv.Visible = False
    End If
End Sub
Private Sub TxtPdv_GotFocus()
    TxtPdv.SelStart = 0
    TxtPdv.SelLength = Len(TxtPdv)
    TxtPdv.BackColor = &H80000016
End Sub
Private Sub TxtPdv_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPdv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       MascTip = "##": MascCpo = TxtPdv: Mascara: TxtPdv = MascRet
       CmdImpOK.SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPdv_LostFocus()
    TxtPdv.BackColor = &H80000005
    If TxtPdv <> "" Then
         MascTip = "##": MascCpo = TxtPdv: Mascara: TxtPdv = MascRet
    End If
End Sub
Private Sub TxtArqProd_GotFocus()
    TxtArqProd.SelStart = 0
    TxtArqProd.SelLength = Len(TxtArqProd)
    TxtArqProd.BackColor = &H80000016
End Sub
Private Sub TxtArqProd_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdImpOK.SetFocus: Exit Sub
End Sub
Private Sub TxtArqProd_LostFocus()
    TxtArqProd.BackColor = &H80000005
    If Right(TxtArqProd, 1) = "\" Then TxtArqProd = Left(TxtArqProd, Len(TxtArqProd) - 1)
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqProd
    Print #1, TxtArqKit
    Print #1, TxtArqVasilhame
    Close 1
End Sub
Private Sub TxtArqKit_GotFocus()
    TxtArqKit.SelStart = 0
    TxtArqKit.SelLength = Len(TxtArqKit)
    TxtArqKit.BackColor = &H80000016
End Sub
Private Sub TxtArqKit_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqKit_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqKit_LostFocus()
    If Right(TxtArqKit, 1) = "\" Then TxtArqKit = Left(TxtArqKit, Len(TxtArqKit) - 1)
    TxtArqKit.BackColor = &H80000005
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqProd
    Print #1, TxtArqKit
    Print #1, TxtArqVasilhame
    Close 1
End Sub
Private Sub TxtArqVasilhame_GotFocus()
    TxtArqVasilhame.SelStart = 0
    TxtArqVasilhame.SelLength = Len(TxtArqVasilhame)
    TxtArqVasilhame.BackColor = &H80000016
End Sub
Private Sub TxtArqVasilhame_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqVasilhame_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqVasilhame_LostFocus()
    If Right(TxtArqVasilhame, 1) = "\" Then TxtArqVasilhame = Left(TxtArqVasilhame, Len(TxtArqVasilhame) - 1)
    TxtArqVasilhame.BackColor = &H80000005
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqProd
    Print #1, TxtArqKit
    Print #1, TxtArqVasilhame
    Close 1
End Sub
Private Sub CmdImpOK_Click()
    '************************************************************************************************************************
    If OptMarca(0).Value = True Then
       Gerar_Br500
       Screen.MousePointer = 0
       Exit Sub
    End If
    '************************************************************************************************************************
    If OptMarca(3).Value = True Then
       Gerar_EConect
       Screen.MousePointer = 0
       Exit Sub
    End If
    '************************************************************************************************************************
    Cancelar = False
    Dim Sort As String
    Dim Prod As String
    Dim Nome As String
    Dim Combustivel As Boolean
    '************************************************************************************************************************
    Dim Dados As String
    '************************************************************************************************************************
    If TxtArqProd = "" Then TxtArqProd.SetFocus: Exit Sub
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    CmdImpOK.Enabled = False
    '************************************************************************************************************************
    Titulo = Me.Caption
    '************************************************************************************************************************
    Me.Caption = UCase("Analisando Preços Praticados ...")
    DoEvents
    '************************************************************************************************************************
    PB_001 (TblWorkEmp("Empresa"))
    '************************************************************************************************************************
    Combustivel = False
    If TabelaExiste("CombCombustivel") And TblWorkEmp("Empresa") >= "36" And TblWorkEmp("Empresa") <= "45" Then
       Combustivel = True
    End If
    '************************************************************************************************************************
    SQL = "UPDATE SicFlagPreco SET "
    SQL = SQL + " Pdv = " + MSqlStr("X")
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    If ChkArquivo(0).Value = 1 Then
        '********************************************************************************************************************
        '**************************** PRODUTOS ******************************************************************************
        '********************************************************************************************************************
        Linhas = 0
        '********************************************************************************************************************
        Me.Caption = UCase("Gerando " + TxtArqProd + "...")
        DoEvents
        '********************************************************************************************************************
        Open TxtArqProd For Output As #1
        '********************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " P.Setor AS Setor," + Chr(13)
        SQL = SQL + " P.Campanha AS Campanha," + Chr(13)
        SQL = SQL + " P.Campanha2 AS Campanha2," + Chr(13)
        SQL = SQL + " P.Ean AS Ean," + Chr(13)
        SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
        SQL = SQL + " P.Ean13 AS Ean13," + Chr(13)
        SQL = SQL + " P.Departamento AS Departamento," + Chr(13)
        SQL = SQL + " P.Situacao AS Situacao," + Chr(13)
        SQL = SQL + " P.Nome AS Nome," + Chr(13)
        SQL = SQL + " P.NomeReduzido AS NomeReduzido," + Chr(13)
        SQL = SQL + " P.NomeComplementar AS NomeComplementar," + Chr(13)
        SQL = SQL + " NVL(P.CoefPreco,0) AS CoefPreco," + Chr(13)
        SQL = SQL + " D.Totalizador AS Totalizador," + Chr(13)
        SQL = SQL + " V.Praticado AS Praticado " + Chr(13)
        SQL = SQL + " FROM CadProduto P, " + Chr(13)
        SQL = SQL + " CadProdutoDepartamento D," + Chr(13)
        SQL = SQL + " CadProdutoPraticado V " + Chr(13)
        SQL = SQL + " WHERE P.Departamento = D.Codigo " + Chr(13)
        SQL = SQL + " AND   P.Codigo = V.Codigo " + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
        '********************************************************************************************************************
        If ChkMix.Value = 1 Then
            SQL = SQL + " AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
        End If
        '********************************************************************************************************************
        SQL = SQL + " ORDER BY P.Codigo"
        '********************************************************************************************************************
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        '********************************************************************************************************************
        Me.Caption = UCase("SELECIONANDO REGISTROS ALTERADOS ...")
        DoEvents
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        Ac = ""
        If Not (TblConsProd.EOF) Then
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                If Cancelar = True Then
                    '********************************************************************************************************
                    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************
                    Unload Me
                    Exit Sub
                End If
                '************************************************************************************************************
                Prod = TblConsProd("Codigo")
                ProdPlu = Mid(TblConsProd("Ean13"), 9, 4)
                NomeComplementar = Left(TblConsProd("NomeComplementar") + Space(50), 50)
                Departamento = TblConsProd("Departamento")
                Situacao = TblConsProd("Situacao")
                Unidade = TblConsProd("Unidade")
                CoefPreco = TblConsProd("CoefPreco")
                Praticado = TblConsProd("Praticado")
                Setor = TblConsProd("Setor")
                '************************************************************************************************************
                If Ac <> Prod Then
                    '********************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '********************************************************************************************************
                    Ac = Prod
                    Campanha = " "
                    PromOk = False
                    ConvenioOk = False
                    '********************************************************************************************************
                    If CoefPreco = 0 Then
                       PraticadoGelado = Praticado
                    Else
                       PraticadoGelado = MFormat(Praticado * CoefPreco, "99999#,##")
                    End If
                    '********************************************************************************************************
                    Me.Caption = UCase("PREPARANDO PARA ATUALIZAR " + TxtArqProd + "         Produto  : " + Prod + " ...")
                    DoEvents
                    '********************************************************************************************************
                    Campanha = Left(MNull(TblConsProd("Campanha")) + " ", 1)
                    Campanha2 = Left(MNull(TblConsProd("Campanha2")) + " ", 1)
                    '********************************************************************************************************
                    If Not (IsNull(TblConsProd("NomeReduzido"))) Then
                        Nome = MChrDos(TblConsProd("NomeReduzido"), True)
                    Else
                        Nome = MChrDos(Left(TblConsProd("Nome"), 20), True)
                    End If
                    NomeBase = MChrDos(TblConsProd("Nome"), True)
                    If Praticado > 0 Then
                        '****************************************************************************************************
                        If Combustivel = True Then
                             SQL = "SELECT Codigo FROM CombCombustivel"
                             SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                             SQL = SQL + " AND   Produto = " + MSqlStr(Prod)
                             Set TblConsCombustivel = AbreTabela.SqlSELECT(SQL)
                             If TblConsCombustivel.EOF Then
                                 Set TblConsCombustivel = Nothing
                                 SQL = "SELECT Codigo FROM CadServico"
                                 SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                                 SQL = SQL + " AND   Produto = " + MSqlStr(Prod)
                                 Set TblConsCombustivel = AbreTabela.SqlSELECT(SQL)
                                 If Not (TblConsCombustivel.EOF) Then
                                    ConvenioOk = True
                                 End If
                             Else
                                 ConvenioOk = True
                             End If
                             Set TblConsCombustivel = Nothing
                        End If
                        If Setor = "80" Or Setor = "90" Then
                           ConvenioOk = True
                        End If
                        '****************************************************************************************************
                        For Fase = 1 To 2
                            If Fase = 1 Then Ean = TblConsProd("Ean") Else Ean = TblConsProd("Ean13")
                            If MVal(Ean) <> 0 Then
                                Dados = ""
                                If OptMarca(1).Value = True Then
                                    '****************************************************************************************
                                    '****************************TECNIX/BETASYS**********************************************
                                    '****************************************************************************************
                                    Dados = Dados + Ean                                                        '001/013 - EAN
                                    Dados = Dados + TblConsProd("Setor")                                       '014/015 - SETOR
                                    Dados = Dados + Left(Nome + Space(18), 18)                                 '016/033 - DESCRIÇÃO
                                    Dados = Dados + Campanha2                                                  '034/034 - CAMPANHA2
                                    Dados = Dados + Campanha                                                   '035/035 - CAMPANHA
                                    MascTip = "##########": MascCpo = Praticado * 100: Mascara
                                    Dados = Dados + MFormat(Praticado * 100, "##########")                     '036/045 - PRATICADO
                                    Dados = Dados + TblConsProd("Totalizador")                                 '046/047 - TOTALIZADOR
                                    If Combustivel = True And ConvenioOk = True Then
                                        Dados = Dados + "L"                                                    '048/048 - PESO VARIAVEL
                                    Else
                                        If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then
                                            If UCase(Unidade) = "KG" Then
                                                Dados = Dados + "S"                                            '048/048 - PESO VARIAVEL
                                            Else
                                                Dados = Dados + "N"                                            '048/048 - PESO VARIAVEL
                                            End If
                                        Else
                                            Dados = Dados + "N"                                                '048/048 - PESO VARIAVEL
                                        End If
                                    End If
                                    Dados = Dados + Left(Prod, 5) + Right(Prod, 1)                             '049/054 - REDUTOR
                                    Dados = Dados + NomeComplementar                                           '055/104 - NOME COMPLEMENTAR
                                    Dados = Dados + MFormat(PraticadoGelado * 100, "##########")               '105/114 - PRATICADO GELADO
                                    If ConvenioOk = True Then
                                        Dados = Dados + "1"                                                    '115/115 - CONVENIO
                                    Else
                                        Dados = Dados + "0"                                                    '115/115 - CONVENIO
                                    End If
                                End If
                                If OptMarca(2).Value = True Then
                                    '****************************************************************************************
                                    '****************************GZ SISTEMAS*************************************************
                                    '****************************************************************************************
                                    SQL = "SELECT Produto FROM CadProdutoKit WHERE Produto = " + MSqlStr(Prod)
                                    Set TblConsKit = AbreTabela.SqlSELECT(SQL)
                                    Kit = "N": If Not (TblConsKit.EOF) Then Kit = "S"
                                    Set TblConsKit = Nothing
                                    '****************************************************************************************
                                    SQL = "SELECT Vasilhame FROM VendaVasilhame WHERE Codigo = " + MSqlStr(Prod)
                                    Set TblConsVas = AbreTabela.SqlSELECT(SQL)
                                    Vasilhame = "0000": If Not (TblConsVas.EOF) Then Vasilhame = MFormat(TblConsVas("Vasilhame"), "####")
                                    Set TblConsVas = Nothing
                                    '****************************************************************************************
                                    If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then
                                       Dados = Dados + MLimpaCpo(Mid(Ean, 8, 6), 20, True, , "E")              '001/020 - REDUTOR
                                       Dados = Dados + MLimpaCpo(Mid(Ean, 9, 4), 20, True, , "Z")              '021/040 - EAN
                                    Else
                                       Dados = Dados + MLimpaCpo(Prod, 20, True, , "E")                        '001/020 - REDUTOR
                                       Dados = Dados + MLimpaCpo(Ean, 20, True, , "Z")                         '021/040 - EAN
                                    End If
                                    Dados = Dados + MLimpaCpo(NomeBase, 40)                                    '041/080 - DESCRIÇÃO
                                    Dados = Dados + MLimpaCpo(Nome, 24)                                        '081/104 - DESCRIÇÃO REDUZIDA
                                    Dados = Dados + Kit                                                        '105/105 - KIT
                                    If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then
                                        Dados = Dados + "kg"                                                   '106/108 - UNIDADE
                                    Else
                                        Dados = Dados + "un"
                                    End If
                                    Dados = Dados + "0000"                                                     '108/111 - LOCALIZACAO
                                    Dados = Dados + TblConsProd("Setor")                                       '112/113 - SETOR
                                    Dados = Dados + MFormat(Praticado * 1000, String(9, "#"))                  '114/122 - PRATICADO
                                    Dados = Dados + MFormat(0, String(9, "#"))                                 '123/131 - PROMOÇÃO
                                    Dados = Dados + MFormat(0, String(12, "#"))                                '132/143 - ESTOQUE
                                    Dados = Dados + "N"                                                        '144/144 - DESCONTO NENHUM
                                    If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then
                                        Dados = Dados + "S"                                                    '145/145 - PESO VARIAVEL
                                    Else
                                        Dados = Dados + "N"
                                    End If
                                    If Prod <> "00001-9" Then
                                        Dados = Dados + "N"                                                    '146/146 - ALTERA PREÇO NO PDV
                                        Dados = Dados + "N"                                                    '147/147 - BLOQUEIA MULTIPLICADOR
                                    Else
                                        Dados = Dados + "T"
                                        Dados = Dados + "S"
                                    End If
                                    Dados = Dados + MFormat(0, String(6, "#"))                                 '148/153 - LEVE X PAGUE Y
                                    Dados = Dados + Departamento                                               '154/155 - DEPARTAMENTO
                                    Dados = Dados + " "                                                        '156/156 - FILLER
                                    Dados = Dados + MFormat(0, String(7, "#"))                                 '157/163 - EMBALAGENS
                                    Dados = Dados + "N"                                                        '164/164 - EMBALAGEM FECHADA
                                    Dados = Dados + MFormat(0, String(4, "#"))                                 '165/168 - DESC.% EMBALAGEM
                                    Dados = Dados + "N"                                                        '169/169 - PEDE DESCR.COMPLEMENTAR
                                    Dados = Dados + String(80, " ")                                            '170/249 - FILLER
                                    Dados = Dados + MFormat(PraticadoGelado * 1000, String(9, "#"))            '250/258 - PRATICADO GELADO
                                    Dados = Dados + "N"                                                        '259/259 - BLOQUEIA VENDA FRACIONADA
                                    Dados = Dados + String(40, " ")                                            '260/299 - REFERENCIA
                                    Dados = Dados + Situacao                                                   '300/302 - SITUACAO TRIBUTARIA
                                    Dados = Dados + "A"                                                        '303/303 - ATIVO
                                    Dados = Dados + Vasilhame                                                  '304/307 - VASILHAME
                                    Dados = Dados + String(81, " ")                                            '308/388 - FILLER
                                    Dados = Dados + String(113, "0")                                           '389/501 - FILLER DEVERSOS
                                    Dados = Dados + String(1, " ")                                             '502/502 - FILLER DEVERSOS
                                    Dados = Dados + String(112, "0")                                           '503/635 - FILLER DEVERSOS
                                    Dados = Dados + String(2, "0")                                             '633/634 - FILLER DEVERSOS
                                    Dados = Dados + String(1, "0")                                             '635/635 - FILLER DEVERSOS
                                End If
                                '********************************************************************************************
                                Print #1, Dados
                                Linhas = Linhas + 1
                                '********************************************************************************************
                            End If
                        Next Fase
                    End If
                End If
                TblConsProd.MoveNext
            Wend
        End If
        Set TblConsProd = Nothing
        '********************************************************************************************************************
    End If
    '************************************************************************************************************************
    If OptMarca(1).Value = True Then
        '********************************************************************************************************************
        '****************************TECNIX/BETASYS**************************************************************************
        '********************************************************************************************************************
        Print #1, String(13, "9");                                                                             '001/013 - EAN FECHAMENTO
        Print #1, MFormat(Linhas, "#####")                                                                     '014/018 - LINHAS
    End If
    '************************************************************************************************************************
    Close #1
    '************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    If Combustivel = True And (OptMarca(1).Value = True) Then
        '********************************************************************************************************************
        '****************************COMBUSTIVEL*****************************************************************************
        '********************************************************************************************************************
        ArqCombustivel = Left(TxtArqProd, Len(TxtArqProd) - Len(MRight(TxtArqProd, "\"))) + "\CHAPAS.RND"
        '********************************************************************************************************************
        Open ArqCombustivel For Output As #1
        '********************************************************************************************************************
        SQL = "SELECT C.Cartao AS Cartao," + Chr(13)
        SQL = SQL + " I.Sequencia AS Sequencia," + Chr(13)
        SQL = SQL + " I.Placa AS Placa," + Chr(13)
        SQL = SQL + " I.LimiteAbastecVr AS Limite," + Chr(13)
        SQL = SQL + " I.SaldoDevedor AS SaldoDevedor," + Chr(13)
        SQL = SQL + " DECODE(NVL(I.Liberado,'00'),'00','00','01') AS Status," + Chr(13)
        SQL = SQL + " NVL(I.Produtos,0) AS Produtos" + Chr(13)
        SQL = SQL + " FROM CombConvenio C,CombConvenioItem I" + Chr(13)
        SQL = SQL + " WHERE C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   C.Codigo  = I.Codigo" + Chr(13)
        SQL = SQL + " ORDER BY C.Cartao,I.Sequencia"
        Set TblConsCombustivel = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCombustivel.EOF) Then
           TblConsCombustivel.MoveFirst
           While Not (TblConsCombustivel.EOF)
              Print #1, MFormat(TblConsCombustivel("Cartao"), "#######");                                      '001/007 - CARTAO
              Print #1, MFormat(TblConsCombustivel("Sequencia"), "###");                                       '008/010 - SEQUENCIA
              Print #1, TblConsCombustivel("Placa");                                                           '011/017 - PLACA
              Print #1, MFormat(TblConsCombustivel("Limite") * 100, "############");                           '018/029 - LIMITE
              Print #1, MFormat(TblConsCombustivel("SaldoDevedor") * 100, "############");                     '030/041 - SALDO DEVEDOR
              Print #1, TblConsCombustivel("Status");                                                          '042/043 - STATUS
              Print #1, TblConsCombustivel("Produtos")                                                         '044/044 - STATUS
              TblConsCombustivel.MoveNext
           Wend
        End If
        Set TblConsCombustivel = Nothing
    End If
    '************************************************************************************************************************
    Close #1
    '************************************************************************************************************************
    If (OptMarca(1).Value = True) Then
        '********************************************************************************************************************
        '**************************** PROMOÇÃO CASADA ***********************************************************************
        '********************************************************************************************************************
        PCasada = Left(TxtArqProd, Len(TxtArqProd) - Len(MRight(TxtArqProd, "\"))) + "PrgPro.Txt"
        '********************************************************************************************************************
        Open PCasada For Output As #1
        '********************************************************************************************************************
        SQL = "SELECT Registro,Quantidade" + Chr(13)
        SQL = SQL + " FROM VarPCasada" + Chr(13)
        SQL = SQL + " WHERE Validade >= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " ORDER BY Registro"
        Set TblConsPCasada = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPCasada.EOF) Then
           TblConsPCasada.MoveFirst
           While Not (TblConsPCasada.EOF)
                '************************************************************************************************************
                Print #1, String(13, "0");                                                                     '001/013 - CÓDIGO BARRAS, PREENCHER COM ZEROS
                Print #1, MFormat(TblConsPCasada("Registro"), "##");                                           '014/015 - CÓDIGO DA PROMOÇÃO
                Print #1, "0";                                                                                 '016/016 - TIPO REGISTRO "0"
                Print #1, MFormat(TblConsPCasada("Quantidade"), "###")                                         '017/019 - QUANTIDADE DE PRODUTOS GERADORES
                '************************************************************************************************************
                SQL = " SELECT P.Ean AS Ean , I.Quantidade" + Chr(13)
                SQL = SQL + " FROM VarPCasadaItem I,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE I.Produto  = P.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Registro  = " + MSqlStr(TblConsPCasada("Registro")) + Chr(13)
                SQL = SQL + " AND   P.Ean <>'00000000000000'" + Chr(13)
                SQL = SQL + " UNION ALL" + Chr(13)
                SQL = SQL + " SELECT P.Ean13 AS Ean13 , I.Quantidade" + Chr(13)
                SQL = SQL + " FROM VarPCasadaItem I,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE I.Produto  = P.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Registro  = " + MSqlStr(TblConsPCasada("Registro")) + Chr(13)
                SQL = SQL + " AND   P.Ean13 <>'00000000000000'"
                Set TblConsPCasadaItem = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsPCasadaItem.EOF) Then
                   TblConsPCasadaItem.MoveFirst
                   While Not (TblConsPCasadaItem.EOF)
                        '****************************************************************************************************
                        Print #1, TblConsPCasadaItem("Ean");                                                   '001/013 - CÓDIGO BARRAS DO PRODUTO GERADOR
                        Print #1, MFormat(TblConsPCasada("Registro"), "##");                                   '014/015 - CÓDIGO DA PROMOÇÃO
                        Print #1, "1";                                                                         '016/016 - TIPO REGISTRO "1"
                        Print #1, "000"                                                                        '017/019 - RESERVADO, PREENCHER COM ZEROS
                        '****************************************************************************************************
                        TblConsPCasadaItem.MoveNext
                    Wend
                End If
                Set TblConsPCasadaItem = Nothing
                '************************************************************************************************************
                SQL = "SELECT DECODE(P.Ean,'00000000000000',P.Ean13,Ean) AS Ean , I.Desconto" + Chr(13)
                SQL = SQL + " FROM VarPCasadaPremio I,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE I.Produto  = P.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Registro  = " + MSqlStr(TblConsPCasada("Registro"))
                Set TblConsPCasadaItem = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsPCasadaItem.EOF) Then
                   TblConsPCasadaItem.MoveFirst
                   While Not (TblConsPCasadaItem.EOF)
                        '****************************************************************************************************
                        Print #1, TblConsPCasadaItem("Ean");                                                   '001/013 - CÓDIGO DE BARRAS DO PRODUTO DE PREMIAÇÃO
                        Print #1, MFormat(TblConsPCasada("Registro"), "##");                                   '014/015 - CÓDIGO DA PROMOÇÃO
                        Print #1, "2";                                                                         '016/016 - TIPO REGISTRO "2"
                        Print #1, MFormat(TblConsPCasadaItem("Desconto") * 10, "###")                          '017/019 - PERCENTUAL DESCONTO
                        '****************************************************************************************************
                        TblConsPCasadaItem.MoveNext
                    Wend
                End If
                Set TblConsPCasadaItem = Nothing
                '************************************************************************************************************
                
                TblConsPCasada.MoveNext
           Wend
        End If
        Set TblConsPCasada = Nothing
    End If
    '************************************************************************************************************************
    Close #1
    '************************************************************************************************************************
    If ArquivExiste(PCasada) Then
        Sort = "F:\UTIL\SORTCOM.COM "
        Sort = Sort + "I 500 CRDELIM;"
        Sort = Sort + "S " + PCasada + ";"
        Sort = Sort + "O " + PCasada + ";"
        Sort = Sort + "K 1,15;"
        Sort = Sort + "P0;"
        Sort = Sort + "GO"
        '********************************************************************************************************************
        Call MShell(Sort, True)
        '********************************************************************************************************************
    End If
    '************************************************************************************************************************
    '******************************* KITS ***********************************************************************************
    '************************************************************************************************************************
    If ChkArquivo(1).Value = 1 Then
        '********************************************************************************************************************
        Linhas = 0
        '********************************************************************************************************************
        Me.Caption = UCase("Gerando " + TxtArqKit + "...")
        DoEvents
        '********************************************************************************************************************
        Open TxtArqKit For Output As #1
        '********************************************************************************************************************
        SQL = "SELECT Produto,Barra FROM CadProdutoKit" + Chr(13)
        '********************************************************************************************************************
        If ChkMix.Value = 1 Then
            SQL = SQL + " WHERE Produto IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
        End If
        '********************************************************************************************************************
        SQL = SQL + " ORDER BY Produto"
        '********************************************************************************************************************
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        '********************************************************************************************************************
        Set TblConsKit = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsKit.EOF) Then
            TblConsKit.MoveFirst
            While Not (TblConsKit.EOF)
                If Cancelar = True Then
                    '********************************************************************************************************
                    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************
                    Unload Me
                    Exit Sub
                End If
                '************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '************************************************************************************************************
                Produto = TblConsKit("Produto")
                KitBarra = TblConsKit("Barra")
                MascTip = "##############": MascCpo = KitBarra: Mascara: KitBarra = MascRet
                '************************************************************************************************************
                Me.Caption = UCase("PREPARANDO PARA ATUALIZAR " + TxtArqKit + "         Produto  : " + Produto + " ...")
                DoEvents
                '************************************************************************************************************
                SQL = "SELECT * FROM CadProdutoKitItem " + Chr(13)
                SQL = SQL + " WHERE" + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(Produto) + Chr(13)
                Set TblConsItem = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsItem.EOF) Then
                    TblConsItem.MoveFirst
                    While Not (TblConsItem.EOF)
                        Prod = TblConsItem("Codigo")
                        ProdKit = TblConsItem("Produto")
                        QtdItem = Fix(TblConsItem("Quantidade") * 100)
                        Praticado = 0
                        '****************************************************************************************************
                        SQL = "SELECT Fator" + Chr(13)
                        SQL = SQL + "FROM CadProdutoKit"
                        SQL = SQL + " WHERE Produto = " + MSqlStr(ProdKit)
                        Set TblConsFator = AbreTabela.SqlSELECT(SQL)
                        Fator = TblConsFator("Fator")
                        If MVal(Fator) = 0 Then Fator = 1
                        Set TblConsProd = Nothing
                        '****************************************************************************************************
                        SQL = "SELECT P.Ean AS Ean," + Chr(13)
                        SQL = SQL + "P.Ean13 AS Ean13," + Chr(13)
                        SQL = SQL + "V.Praticado AS Praticado" + Chr(13)
                        SQL = SQL + "FROM CadProduto P,CadProdutoPraticado V" + Chr(13)
                        SQL = SQL + " WHERE P.Codigo = " + MSqlStr(Prod) + Chr(13)
                        SQL = SQL + " AND   P.Codigo = V.Codigo " + Chr(13)
                        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
                        '****************************************************************************************************
                        If Not (TblConsProd.EOF) Then
                            '************************************************************************************************
                            Praticado = Round(TblConsProd("Praticado") * Fator, 2)
                            If Praticado > 0 Then
                                For Fase = 1 To 1
                                    If Fase = 1 Then
                                        'Ean = TblConsProd("Ean")
                                        Ean = Vinculo_Ean(TblConsProd("Ean"), TblConsProd("Ean13"))
                                    Else
                                        Ean = TblConsProd("Ean13")
                                    End If
                                    If MVal(Ean) <> 0 Then
                                        Dados = ""
                                        If OptMarca(1).Value = True Then
                                            '********************************************************************************
                                            '****************************TECNIX/BETASYS**************************************
                                            '********************************************************************************
                                            Dados = Dados + KitBarra                                                   '001/014 - KIT BARRA
                                            Dados = Dados + Ean                                                        '015/027 - PROD BARRA
                                            MascTip = "######": MascCpo = QtdItem: Mascara
                                            Dados = Dados + MascRet                                                    '028/033 - QUANTIDADE
                                            MascTip = "##########": MascCpo = Praticado * 100: Mascara
                                            Dados = Dados + MascRet                                                    '034/043 - PRATICADO
                                        End If
                                        If OptMarca(2).Value = True Then
                                            '********************************************************************************
                                            '****************************GZ SISTEMAS*****************************************
                                            '********************************************************************************
                                            Dados = Dados + MLimpaCpo(Prod, 20, True, , "E")                           '001/020 - REDUTOR
                                            Dados = Dados + MLimpaCpo(ProdKit, 20, True, , "E")                        '021/040 - REDUTOR DO ITEM
                                            Dados = Dados + MFormat(QtdItem * 1000, String(7, "#"))                    '041/047 - QUANTIDADE
                                            Dados = Dados + MFormat(Praticado * 1000, String(9, "#"))                  '048/056 - PRATICADO
                                            Dados = Dados + String(24, " ")                                            '057/080 - DESCR.RESUMIDA
                                            Dados = Dados + MFormat(Praticado * 1000, String(9, "#"))                  '081/089 - PROMOÇÃO
                                            Dados = Dados + MFormat(Praticado * 1000, String(9, "#"))                  '090/098 - ATACADO
                                            Dados = Dados + MFormat(Praticado * 1000, String(9, "#"))                  '088/107 - ESPECIAL
                                            '********************************************************************************
                                        End If
                                        '************************************************************************************
                                        Print #1, Dados
                                        Linhas = Linhas + 1
                                        '************************************************************************************
                                    End If
                                Next Fase
                            End If
                        End If
                        Set TblConsProd = Nothing
                        TblConsItem.MoveNext
                    Wend
                    Set TblConsItem = Nothing
                End If
                TblConsKit.MoveNext
            Wend
        End If
        Set TblConsKit = Nothing
        '********************************************************************************************************************
            If OptMarca(1).Value = True Then
            '****************************************************************************************************************
            '************************************************TECNIX/BETASYS**************************************************
            '****************************************************************************************************************
            Print #1, String(13, "9");                                                                '001/013 - EAN FECHAMENTO
            Print #1, MFormat(Linhas, "#####")                                                        '014/018 - LINHAS
        End If
        '********************************************************************************************************************
        Close #1
        '********************************************************************************************************************
 
    End If
    '************************************************************************************************************************
    '*************************************************** VASILHAMES *********************************************************
    '************************************************************************************************************************
    If ChkArquivo(2).Value = 1 Then
        '********************************************************************************************************************
        Linhas = 0
        '********************************************************************************************************************
        Me.Caption = UCase("Gerando " + TxtArqVasilhame + "...")
        DoEvents
        '********************************************************************************************************************
        Open TxtArqVasilhame For Output As #1
        '********************************************************************************************************************
        SQL = "SELECT COUNT(*) FROM CadProdutoVasilhame" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '********************************************************************************************************************
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        '********************************************************************************************************************
        SQL = "SELECT * FROM CadProdutoVasilhame" + Chr(13)
        SQL = SQL + " ORDER BY Produto"
        Set TblConsVas = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVas.EOF) Then
            TblConsVas.MoveFirst
            While Not (TblConsVas.EOF)
                If Cancelar = True Then
                    '********************************************************************************************************
                    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************
                    Unload Me
                    Exit Sub
                End If
                '************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '************************************************************************************************************
                Produto = TblConsVas("Produto")
                '************************************************************************************************************
                Me.Caption = UCase("PREPARANDO PARA ATUALIZAR " + TxtArqKit + "         Produto  : " + Produto + " ...")
                DoEvents
                '************************************************************************************************************
               'Praticado = VerificarPrecoVenda(Produto, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
                Praticado = VerificarPraticado(TblWorkEmp("Empresa"), Prod)
                '************************************************************************************************************
                If Praticado > 0 Then
                    SQL = "SELECT EAN,EAN13 FROM CadProduto" + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsVas("Produto"))
                    Set TblConsEan = AbreTabela.SqlSELECT(SQL)
                    If MVal(TblConsEan("Ean")) <> 0 Then
                       Ean = TblConsEan("Ean")
                    Else
                       Ean = TblConsEan("Ean13")
                    End If
                    Set TblConsEan = Nothing
                    '********************************************************************************************************
                    If MVal(Ean) <> 0 Then
                        If OptMarca(1).Value = True Then
                            '************************************************************************************************
                            '****************************TECNIX/BETASYS******************************************************
                            '************************************************************************************************
                            SQL = " SELECT Ean" + Chr(13)
                            SQL = SQL + " FROM (" + Chr(13)
                            SQL = SQL + "       SELECT P.Ean AS Ean" + Chr(13)
                            SQL = SQL + "       FROM VendaVasilhame V,CadProduto P" + Chr(13)
                            SQL = SQL + "       WHERE V.Codigo = P.Codigo" + Chr(13)
                            SQL = SQL + "       AND V.Vasilhame =" + MSqlStr(TblConsVas("Codigo")) + Chr(13)
                            SQL = SQL + "       AND P.Ean <> '0000000000000'" + Chr(13)
                            SQL = SQL + "       UNION " + Chr(13)
                            SQL = SQL + "       SELECT P.Ean13 AS Ean" + Chr(13)
                            SQL = SQL + "       FROM VendaVasilhame V,CadProduto P" + Chr(13)
                            SQL = SQL + "       WHERE V.Codigo = P.Codigo" + Chr(13)
                            SQL = SQL + "       AND V.Vasilhame =" + MSqlStr(TblConsVas("Codigo")) + Chr(13)
                            SQL = SQL + "       AND P.Ean13 <> '0000000000000'" + Chr(13)
                            SQL = SQL + "      )"
                            Set TblConsVasItem = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVasItem.EOF) Then
                                TblConsVasItem.MoveFirst
                                While Not (TblConsVasItem.EOF)
                                    Dados = ""
                                    Dados = Dados + MLimpaCpo(TblConsVas("Codigo"), 4, True, "Z")             '001/004 - CODIGO
                                    Dados = Dados + MLimpaCpo(TblConsVas("Nome"), 20, False, "E")             '005/024 - DESCRICAO
                                    Dados = Dados + MFormat(Praticado * 100, String(8, "#"))                  '025/032 - PRATICADO
                                    Dados = Dados + MLimpaCpo(Ean, 13, True, "E")                             '033/045 - EAN VASILHAME
                                    Dados = Dados + MLimpaCpo(TblConsVasItem("Ean"), 13, True, "E")           '045/058 - EAN PRODUTO
                                    Print #1, Dados
                                    Linhas = Linhas + 1
                                    TblConsVasItem.MoveNext
                                Wend
                            End If
                            Set TblConsVasItem = Nothing
                            '****************************************************************************************************
                        End If
                        If OptMarca(2).Value = True Then
                            '****************************************************************************************************
                            '****************************GZ SISTEMAS*************************************************************
                            '****************************************************************************************************
                            Dados = ""
                            Dados = Dados + MLimpaCpo(TblConsVas("Codigo"), 4, True, "Z")             '001/004 - CODIGO
                            Dados = Dados + MLimpaCpo(TblConsVas("Nome"), 20, False, "E")             '005/024 - DESCRICAO
                            Dados = Dados + MFormat(Praticado * 100, String(8, "#"))                  '025/032 - PRATICADO
                            Dados = Dados + MLimpaCpo(Ean, 20, True, "E")                             '033/052 - PRODUTO
                            Print #1, Dados
                            Linhas = Linhas + 1
                            '****************************************************************************************************
                        End If
                    End If
                End If
                TblConsVas.MoveNext
            Wend
        End If
        Close #1
        Set TblConsVas = Nothing
        '************************************************************************************************************************
        If OptMarca(1).Value = True Then
            Sort = "F:\UTIL\SORTCOM.COM "
            Sort = Sort + "I 500 CRDELIM;"
            Sort = Sort + "S " + TxtArqVasilhame + ";"
            Sort = Sort + "O " + TxtArqVasilhame + ";"
            Sort = Sort + "K 33,52;"
            Sort = Sort + "P0;"
            Sort = Sort + "GO"
            '********************************************************************************************************************
            Call MShell(Sort, True)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Me.Caption = Titulo
    DoEvents
    Me.Hide
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub Gerar_EConect()
    Dim DataHora As String
    Dim Tb_BdComum_Ctrl As Double
    '****************************************************************************************************************************
    DataHora = "TO_DATE ('" + Format(Date, "DD/MM/YYYY") + " " + CStr(Time) + "','DD/MM/RRRR HH24:MI:SS')"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando Preços Praticados ...")
    DoEvents
    '****************************************************************************************************************************
    PB_001 (TblWorkEmp("Empresa"))
    '****************************************************************************************************************************
    SQL = "SELECT CadEmpresa.Cnpj AS Cnpj, CadEmpresa.Codigo as Codigo ,Cep.Uf AS Uf FROM CadEmpresa,Cep  WHERE CadEmpresa.Cep=Cep.Codigo AND CadEmpresa.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmitenteUF = TblCons("UF")
    CnpjEmp = TblCons("Cnpj")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando : TB_BDCOMUM_AGEND_CARGA ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT MAX(NUMERO_CARGA) FROM " + CaminhoCliente + ".TB_BDCOMUM_AGEND_CARGA" + Chr(13)
    SQL = SQL + " WHERE TRUNC(DATA_CARGA) = " + MSqlDat(Format(Date, "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + " AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Numero_Carga = MVal(TblCons(0)) + 1
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDCOMUM_AGEND_CARGA (" + Chr(13)
    SQL = SQL + " DATA_CARGA," + Chr(13)
    SQL = SQL + " NUMERO_LOJA," + Chr(13)
    SQL = SQL + " NUMERO_CARGA," + Chr(13)
    SQL = SQL + " NUMERO_PDV," + Chr(13)
    SQL = SQL + " HORA_CARGA," + Chr(13)
    SQL = SQL + " CARGA_PARCIAL," + Chr(13)
    SQL = SQL + " DATA_HORA_PARCIAL," + Chr(13)
    SQL = SQL + " SITUACAO_CARGA," + Chr(13)
    SQL = SQL + " CONFIGURACAO," + Chr(13)
    SQL = SQL + " NATUREZA_TRIBUTACAO," + Chr(13)
    SQL = SQL + " FINALIZADORA," + Chr(13)
    SQL = SQL + " PRODUTO," + Chr(13)
    SQL = SQL + " USUARIO," + Chr(13)
    SQL = SQL + " CLIENTE_EMPRESA_CONV," + Chr(13)
    SQL = SQL + " CADASTRO_GERAL," + Chr(13)
    SQL = SQL + " CADASTRO_ESPECIFICO," + Chr(13)
    SQL = SQL + " PROTECAO_TELA)" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + " TRUNC(SYSDATE)" + "," + Chr(13)                                                                   'DATA_CARGA
    SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)                                                      'NUMERO_LOJA
    SQL = SQL + MSqlNum(Numero_Carga) + "," + Chr(13)                                                               'NUMERO_CARGA
    If OptCarga(1).Value = True Then
       SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                       'NUMERO_PDV
    End If
    If OptCarga(2).Value = True Then
       SQL = SQL + MSqlNum(-1) + "," + Chr(13)                                                                      'NUMERO_PDV
    End If
    If OptCarga(3).Value = True Then
       SQL = SQL + MSqlNum(TxtPdv) + "," + Chr(13)                                                                  'NUMERO_PDV
    End If
    SQL = SQL + DataHora + "," + Chr(13)                                                                            'HORA_CARGA
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'CARGA_PARCIAL
    SQL = SQL + DataHora + "," + Chr(13)                                                                            'DATA_HORA_PARCIAL
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'SITUACAO_CARGA
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'CONFIGURACAO
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'NATUREZA_TRIBUTACAO
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'FINALIZADORA
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'PRODUTO
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'USUARIO
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'CLIENTE_EMPRESA_CONV
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'CADASTRO_GERAL
    SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                          'CADASTRO_ESPECIFICO
    SQL = SQL + MSqlNum(1) + ")"                                                                                    'PROTECAO_TELA
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando : TB_BDC_NIVEL_PRECO ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT MAX(ID_BDCOMUM) FROM " + CaminhoCliente + ".TB_BDC_NIVEL_PRECO"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Numero_Carga = MVal(TblCons(0)) + 1
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_NIVEL_PRECO (" + Chr(13)
    SQL = SQL + " ID_BDCOMUM," + Chr(13)
    SQL = SQL + " IND_IMPORTACAO," + Chr(13)
    SQL = SQL + " DAT_ATUALIZACAO," + Chr(13)
    SQL = SQL + " CODIGO_NIVEL," + Chr(13)
    SQL = SQL + " DESCRICAO)" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlNum(Numero_Carga) + "," + Chr(13)                                                               'ID_BDCOMUM
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'IND_IMPORTACAO
    SQL = SQL + DataHora + "," + Chr(13)                                                                            'DAT_ATUALIZACAO
    SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)                                                      'CODIGO_NIVEL
    SQL = SQL + MSqlStr("NIVEL PREÇO " + TblWorkEmp("Empresa")) + ")"                                               'DESCRICAO
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando : TB_BDCOMUM_CONTROLE ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + CaminhoCliente + ".TB_BDCOMUM_CONTROLE SET" + Chr(13)
    SQL = SQL + " SITUACAO_IMP = " + MSqlNum(11) + "," + Chr(13)
    SQL = SQL + " DATA_HORA_IMP = SYSDATE" + "," + Chr(13)
    SQL = SQL + " IMPORTACAO_TOTAL = 0," + Chr(13)
    SQL = SQL + " SITUACAO_APOS_IMP = " + MSqlNum(12)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando Produtos : TB_BDC_SECAO_GRUPO_SUB ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = "TRUNCATE TABLE " + CaminhoCliente + ".TB_BDC_SECAO_GRUPO_SUB"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_SECAO_GRUPO_SUB (" + Chr(13)
    SQL = SQL + " ID_BDCOMUM," + Chr(13)
    SQL = SQL + " IND_IMPORTACAO," + Chr(13)
    SQL = SQL + " DAT_ATUALIZACAO," + Chr(13)
    SQL = SQL + " CODIGO_SECAO," + Chr(13)
    SQL = SQL + " CODIGO_GRUPO," + Chr(13)
    SQL = SQL + " CODIGO_SUB_GRUPO," + Chr(13)
    SQL = SQL + " CODIGO_NIVEL," + Chr(13)
    SQL = SQL + " DESCRICAO," + Chr(13)
    SQL = SQL + " IMAGEM," + Chr(13)
    SQL = SQL + " DESCONTO," + Chr(13)
    SQL = SQL + " PERMITE_MULTIPLICAR," + Chr(13)
    SQL = SQL + " SOLICITA_SUPERVISOR_MULTIPLIC)" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " ROWNUM," + Chr(13)                                                                                'ID_BDCOMUM
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'IND_IMPORTACAO
    SQL = SQL + DataHora + "," + Chr(13)                                                                            'DAT_ATUALIZACAO
    SQL = SQL + " Codigo" + "," + Chr(13)                                                                           'CODIGO_SECAO
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'CODIGO_GRUPO
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'CODIGO_SUB_GRUPO
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'CODIGO_NIVEL
    SQL = SQL + " Nome" + "," + Chr(13)                                                                             'DESCRICAO
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'IMAGEM
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'DESCONTO
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                          'PERMITE_MULTIPLICAR
    SQL = SQL + MSqlNum(0) + Chr(13)                                                                                'SOLICITA_SUPERVISOR_MULTI
    SQL = SQL + " FROM CadProdutoSetor"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando Produtos : TB_BDC_PROD_EAN ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = "TRUNCATE TABLE " + CaminhoCliente + ".TB_BDC_PROD_EAN"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " ROWNUM," + Chr(13)
    SQL = SQL + " " + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + " " + DataHora + "," + Chr(13)
    SQL = SQL + " T.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT *" + Chr(13)
    SQL = SQL + "       FROM (" + Chr(13)
    SQL = SQL + "             SELECT" + Chr(13)
    SQL = SQL + "             CASE WHEN SUBSTR(P.EAN,1,8) = '00000002' AND SUBSTR(P.EAN,13,1) = '0' THEN" + Chr(13)
    SQL = SQL + "                  SUBSTR(P.EAN,9,4)" + Chr(13)
    SQL = SQL + "             ELSE" + Chr(13)
    SQL = SQL + "                  P.EAN" + Chr(13)
    SQL = SQL + "             END  AS Ean," + Chr(13)
    SQL = SQL + "             REPLACE(P.Codigo,'-','') AS Codigo," + Chr(13)
    SQL = SQL + "             1 AS Quantidade," + Chr(13)
    SQL = SQL + "             P.Unidade AS Unidade," + Chr(13)
    SQL = SQL + "             0 AS Divisao," + Chr(13)
    SQL = SQL + "             P.CompraFator AS Embalagem" + Chr(13)
    SQL = SQL + "             FROM CadProduto P" + Chr(13)
    SQL = SQL + "             WHERE P.Ean <> '0000000000000'" + Chr(13)
    SQL = SQL + "             AND   P.Codigo > '00000-0'" + Chr(13)
    SQL = SQL + "             AND   P.Codigo IN (SELECT Codigo FROM CadProdutoPraticado WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Praticado > 0)" + Chr(13)
    SQL = SQL + "             AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    If ChkMix.Value = 1 Then
        SQL = SQL + "             AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
    End If
   '****************************************************************************************************************************
    SQL = SQL + "             UNION" + Chr(13)
   '****************************************************************************************************************************
    SQL = SQL + "             SELECT" + Chr(13)
    SQL = SQL + "             CASE WHEN SUBSTR(P.EAN13,1,8) = '00000002' AND SUBSTR(P.EAN13,13,1) = '0' THEN" + Chr(13)
    SQL = SQL + "                  SUBSTR(P.EAN13,9,4)" + Chr(13)
    SQL = SQL + "             ELSE" + Chr(13)
    SQL = SQL + "                  P.EAN13" + Chr(13)
    SQL = SQL + "             END  AS Ean," + Chr(13)
    SQL = SQL + "             REPLACE(P.Codigo,'-','') AS Codigo," + Chr(13)
    SQL = SQL + "             1 AS Quantidade," + Chr(13)
    SQL = SQL + "             P.Unidade AS Unidade," + Chr(13)
    SQL = SQL + "             0 AS Divisao," + Chr(13)
    SQL = SQL + "             P.CompraFator AS Embalagem" + Chr(13)
    SQL = SQL + "             FROM CadProduto P" + Chr(13)
    SQL = SQL + "             WHERE P.Ean13 <> '0000000000000'" + Chr(13)
    SQL = SQL + "             AND   P.Codigo > '00000-0'" + Chr(13)
    SQL = SQL + "             AND   P.Codigo IN (SELECT Codigo FROM CadProdutoPraticado WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Praticado > 0)" + Chr(13)
    SQL = SQL + "             AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    If ChkMix.Value = 1 Then
        SQL = SQL + "             AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
    End If
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + "       ORDER BY EAN" + Chr(13)
    SQL = SQL + "      ) T"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
  ' SQL = " SELECT MAX(ID_BDCOMUM) FROM " + CaminhoCliente + ".TB_BDC_PROD_EAN"
  ' Set TblCons = AbreTabela.SqlSELECT(SQL)
  ' MAX_Id_BDComum = MVal(TblCons(0))
  ' Set TblCons = Nothing
  ' '****************************************************************************************************************************
  ' SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
  ' SQL = SQL + " SELECT" + Chr(13)
  ' SQL = SQL + " ID_BDCOMUM + " + MSqlNum(MAX_Id_BDComum) + "," + Chr(13)
  ' SQL = SQL + " IND_IMPORTACAO" + "," + Chr(13)
  ' SQL = SQL + " DAT_ATUALIZACAO" + "," + Chr(13)
  ' SQL = SQL + " CODIGO_PRODUTO" + "," + Chr(13)
  ' SQL = SQL + " CODIGO_PRODUTO" + "," + Chr(13)
  ' SQL = SQL + " QUANTIDADE" + "," + Chr(13)
  ' SQL = SQL + " EMBALAGEM" + "," + Chr(13)
  ' SQL = SQL + " DIVISAO" + "," + Chr(13)
  ' SQL = SQL + " QTD_EMBALAGEM" + Chr(13)
  ' SQL = SQL + " FROM " + CaminhoCliente + ".TB_BDC_PROD_EAN E,CADPRODUTO P" + Chr(13)
  ' SQL = SQL + " WHERE Trim(REPLACE(P.CODIGO,'-','')) = E.CODIGO_PRODUTO" + Chr(13)
  ' SQL = SQL + " AND     (" + Chr(13)
  ' SQL = SQL + "          SUBSTR(P.EAN,1,8) = '00000002' AND SUBSTR(P.EAN,13,1) = '0'" + Chr(13)
  ' SQL = SQL + "          OR" + Chr(13)
  ' SQL = SQL + "          SUBSTR(P.EAN13,1,8) = '00000002' AND SUBSTR(P.EAN13,13,1) = '0'" + Chr(13)
  ' SQL = SQL + "          )" + Chr(13)
  ' SQL = SQL + " ORDER BY ID_BDCOMUM"
  ' AbreTabela.SqlSELECT (SQL)
  ' '****************************************************************************************************************************
  ' Me.Caption = UCase("Excluindo Duplicados : TB_BDC_PROD_EAN ...")
  ' DoEvents
  ' '****************************************************************************************************************************
  ' SQL = " SELECT COUNT(*) FROM " + Chr(13)
  ' SQL = SQL + " (" + Chr(13)
  ' SQL = SQL + " SELECT CODIGO_PRODUTO" + Chr(13)
  ' SQL = SQL + " FROM" + Chr(13)
  ' SQL = SQL + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
  ' SQL = SQL + " GROUP BY" + Chr(13)
  ' SQL = SQL + " CODIGO_PRODUTO" + Chr(13)
  ' SQL = SQL + " HAVING  COUNT(*) > 1"
  ' SQL = SQL + " )"
  ' Set TblCons = AbreTabela.SqlSELECT(SQL)
  ' If TblCons(0) > 0 Then
  '     Set TblCons = Nothing
  '     SQL = " DELETE " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
  '     SQL = SQL + " WHERE" + Chr(13)
  '     SQL = SQL + " ROWID IN (" + Chr(13)
  '     SQL = SQL + "           SELECT RWID FROM" + Chr(13)
  '     SQL = SQL + "                          (" + Chr(13)
  '     SQL = SQL + "                           SELECT MAX(ROWID) AS RWID,CODIGO_PRODUTO" + Chr(13)
  '     SQL = SQL + "                           FROM" + Chr(13)
  '     SQL = SQL + "                           " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
  '     SQL = SQL + "                           WHERE" + Chr(13)
  '     SQL = SQL + "                           (CODIGO_PRODUTO)" + Chr(13)
  '     SQL = SQL + "                           IN(" + Chr(13)
  '     SQL = SQL + "                              SELECT CODIGO_PRODUTO" + Chr(13)
  '     SQL = SQL + "                              FROM" + Chr(13)
  '     SQL = SQL + "                              " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
  '     SQL = SQL + "                              GROUP BY" + Chr(13)
  '     SQL = SQL + "                              CODIGO_PRODUTO" + Chr(13)
  '     SQL = SQL + "                              HAVING  COUNT(*) > 1" + Chr(13)
  '     SQL = SQL + "                              )" + Chr(13)
  '     SQL = SQL + "                            GROUP BY" + Chr(13)
  '     SQL = SQL + "                            CODIGO_PRODUTO" + Chr(13)
  '     SQL = SQL + "                          )" + Chr(13)
  '     SQL = SQL + "          )"
  '     AbreTabela.SqlSELECT (SQL)
  ' End If
  ' Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando Produtos : TB_BDC_PRODUTO ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + CaminhoCliente + ".TB_BDC_PRODUTO"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "DELETE " + CaminhoCliente + ".TB_BDC_NIV_PRC_PROD" + Chr(13)
    SQL = SQL + " WHERE CODIGO_NIVEL = " + MSqlNum(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE " + CaminhoCliente + ".TB_BDC_PRODUTO" + Chr(13)
    SQL = SQL + " WHERE CODIGO_NIVEL = " + MSqlNum(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT TB_BDC_PRODUTO FROM " + CaminhoCliente + ".TB_BDCOMUM_CTRL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " INSERT INTO " + CaminhoCliente + ".TB_BDCOMUM_CTRL (TB_BDC_PRODUTO) VALUES (0)"
        AbreTabela.SqlSELECT (SQL)
        Tb_BdComum_Ctrl = 0
    Else
        Tb_BdComum_Ctrl = TblCons(0)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT"
    SQL = SQL + " Codigo_Produto AS Codigo" + Chr(13)
    SQL = SQL + " FROM " + CaminhoCliente + ".TB_BDC_PROD_EAN" + Chr(13)
    SQL = SQL + " GROUP BY Codigo_Produto " + Chr(13)
    SQL = SQL + " ORDER BY Codigo_Produto "
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsPdv = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsPdv.EOF) Then
        TblConsPdv.MoveFirst
        While Not (TblConsPdv.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Produto = PFormat(TblConsPdv("Codigo"), "#####-#")
            '********************************************************************************************************************
            Me.Caption = UCase("Analisando-TB_BDC_PRODUTO : " + Produto + " ...")
            DoEvents
            '********************************************************************************************************************
            'Praticado = VerificarPrecoVenda(Produto, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
            ' Praticado = VerificarPraticado(TblWorkEmp("Empresa"), Produto)
            '********************************************************************************************************************
            SQL = "SELECT  Praticado " + Chr(13)
            SQL = SQL + " FROM  CadProdutoPraticado" + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(Produto) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            '****************************************************************************************************************************
            Set TblConsPrat = AbreTabela.SqlSELECT(SQL)
            Praticado = TblConsPrat(0)
            Set TblConsPrat = Nothing
            '********************************************************************************************************************
            If Praticado > 0 Then
                SQL = " SELECT"
                SQL = SQL + " P.Nome AS Descricao," + Chr(13)
                SQL = SQL + " P.NomeReduzido AS Descricao_Reduzida," + Chr(13)
                SQL = SQL + " P.Unidade AS Embalagem," + Chr(13)
                SQL = SQL + " P.Setor AS Setor," + Chr(13)
                SQL = SQL + " P.Ean AS Ean," + Chr(13)
                SQL = SQL + " P.Ean13 AS Ean13," + Chr(13)
                SQL = SQL + " DECODE(D.Isentas,100,'I',DECODE(D.Outras,100,'F','T'||TRIM(TO_CHAR(TRUNC(D.Aliquota),'09')))) AS Natureza" + Chr(13)
                SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D" + Chr(13)
                SQL = SQL + " WHERE P.Codigo = " + MSqlStr(Produto) + Chr(13)
                SQL = SQL + " AND   P.Departamento = D.Codigo"
                Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
1000
                Tb_BdComum_Ctrl = Tb_BdComum_Ctrl + 1
                '****************************************************************************************************************
                SQL = " SELECT ID_BDCOMUM FROM " + CaminhoCliente + ".TB_BDC_PRODUTO WHERE ID_BDCOMUM = " + MSqlNum(Tb_BdComum_Ctrl)
                Set TblConsProOK = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsProOK.EOF) Then
                    Set TblConsProOK = Nothing
                    GoTo 1000
                End If
                Set TblConsProOK = Nothing
                '****************************************************************************************************************
                SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_NIV_PRC_PROD (" + Chr(13)
                SQL = SQL + " ID_BDCOMUM," + Chr(13)
                SQL = SQL + " IND_IMPORTACAO," + Chr(13)
                SQL = SQL + " DAT_ATUALIZACAO," + Chr(13)
                SQL = SQL + " CODIGO_NIVEL," + Chr(13)
                SQL = SQL + " CODIGO_PRODUTO," + Chr(13)
                SQL = SQL + " DATA_PRECO," + Chr(13)
                SQL = SQL + " PRECO," + Chr(13)
                SQL = SQL + " QTD_ATACADO," + Chr(13)
                SQL = SQL + " PRECO_ATACADO)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlNum(Tb_BdComum_Ctrl) + "," + Chr(13)
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                SQL = SQL + DataHora + "," + Chr(13)
                SQL = SQL + MSqlNum(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPdv("Codigo")) + "," + Chr(13)
                SQL = SQL + DataHora + "," + Chr(13)
                SQL = SQL + MSqlNum(Praticado) + "," + Chr(13)
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                SQL = SQL + MSqlNum(0) + ")"
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " INSERT INTO  " + CaminhoCliente + ".TB_BDC_PRODUTO (" + Chr(13)
                SQL = SQL + " ID_BDCOMUM," + Chr(13)
                SQL = SQL + " IND_IMPORTACAO," + Chr(13)
                SQL = SQL + " DAT_ATUALIZACAO," + Chr(13)
                SQL = SQL + " CODIGO_PRODUTO," + Chr(13)
                SQL = SQL + " CODIGO_ASSOCIADO," + Chr(13)
                SQL = SQL + " CODIGO_NIVEL," + Chr(13)
                SQL = SQL + " CODIGO_SECAO," + Chr(13)
                SQL = SQL + " CODIGO_GRUPO," + Chr(13)
                SQL = SQL + " CODIGO_SUB_GRUPO," + Chr(13)
                SQL = SQL + " CODIGO_NATUREZA," + Chr(13)
                SQL = SQL + " DESCRICAO," + Chr(13)
                SQL = SQL + " DESCRICAO_REDUZIDA," + Chr(13)
                SQL = SQL + " EMBALAGEM," + Chr(13)
                SQL = SQL + " PESAVEL," + Chr(13)
                SQL = SQL + " ESTADO_ORIGEM," + Chr(13)
                SQL = SQL + " MAXIMO_MULTIPLICACAO," + Chr(13)
                SQL = SQL + " FRACAO," + Chr(13)
                SQL = SQL + " VENDE_PESO_PADRAO," + Chr(13)
                SQL = SQL + " PESO_PADRAO," + Chr(13)
                SQL = SQL + " TIPO_DESCONTO," + Chr(13)
                SQL = SQL + " DESCONTO," + Chr(13)
                SQL = SQL + " DIFERENCIADO," + Chr(13)
                SQL = SQL + " PESQUISA," + Chr(13)
                SQL = SQL + " CONJUNTO_PRODUTO," + Chr(13)
                SQL = SQL + " IMAGEM," + Chr(13)
                SQL = SQL + " DATA_INICIAL_LIBERACAO," + Chr(13)
                SQL = SQL + " DATA_FINAL_LIBERACAO," + Chr(13)
                SQL = SQL + " MODALIDADE," + Chr(13)
                SQL = SQL + " ETIQUETA_ANTI_FURTO," + Chr(13)
                SQL = SQL + " REFCALORIAS," + Chr(13)
                SQL = SQL + " PORCAO," + Chr(13)
                SQL = SQL + " UNIDADE_REF," + Chr(13)
                SQL = SQL + " SOLICITA_SUPERVISOR," + Chr(13)
                SQL = SQL + " QTDE_MAXIMA_CUPOM," + Chr(13)
                SQL = SQL + " PRAZO_VALIDADE," + Chr(13)
                SQL = SQL + " TECLA_ASSOCIADA," + Chr(13)
                SQL = SQL + " UNIDADE_PORCAO," + Chr(13)
                SQL = SQL + " PARTE_INTEIRA_MC," + Chr(13)
                SQL = SQL + " PARTE_DECIMAL_MC," + Chr(13)
                SQL = SQL + " MEDIDA_CASEIRA," + Chr(13)
                SQL = SQL + " DESCRICAO_ETIQUETA)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlNum(Tb_BdComum_Ctrl) + "," + Chr(13)                                                'ID_BDCOMUM
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'IND_IMPORTACAO
                SQL = SQL + DataHora + "," + Chr(13)                                                                'DAT_ATUALIZACAO
                SQL = SQL + MSqlNum(TblConsPdv("Codigo")) + "," + Chr(13)                                           'CODIGO_PRODUTO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'CODIGO_ASSOCIADO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'CODIGO_NIVEL
                SQL = SQL + MSqlNum(TblConsPro("Setor")) + "," + Chr(13)                                            'CODIGO_SECAO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'CODIGO_GRUPO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'CODIGO_SUB_GRUPO
                SQL = SQL + MSqlStr(TblConsPro("Natureza")) + "," + Chr(13)                                         'CODIGO_NATUREZA
                SQL = SQL + MSqlStr(TblConsPro("Descricao")) + "," + Chr(13)                                        'DESCRICAO
                SQL = SQL + MSqlStr(TblConsPro("Descricao_Reduzida")) + "," + Chr(13)                               'DESCRICAO_REDUZIDA
                SQL = SQL + MSqlStr(TblConsPro("Embalagem")) + "," + Chr(13)                                        'EMBALAGEM
                Pesavel = False
                If Left(TblConsPro("Ean"), 8) = "00000002" And Right(TblConsPro("Ean"), 1) = "0" And UCase(TblConsPro("Embalagem")) = UCase("KG") Then Pesavel = True
                If Left(TblConsPro("Ean13"), 8) = "00000002" And Right(TblConsPro("Ean13"), 1) = "0" And UCase(TblConsPro("Embalagem")) = UCase("KG") Then Pesavel = True
                If Pesavel = False Then
                    SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                        'PESAVEL
                Else
                    SQL = SQL + MSqlStr("1") + "," + Chr(13)                                                        'PESAVEL
                End If
                SQL = SQL + MSqlStr(EmitenteUF) + "," + Chr(13)                                                     'ESTADO_ORIGEM
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'MAXIMO_MULTIPLICACAO
                If Pesavel = False Then
                    SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                        'FRACAO
                Else
                    SQL = SQL + MSqlStr("1") + "," + Chr(13)                                                        'FRACAO
                End If
                SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                            'VENDE_PESO_PADRAO
                
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'PESO_PADRAO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'TIPO_DESCONTO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'DESCONTO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'DIFERENCIADO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'PESQUISA
                SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                            'CONJUNTO_PRODUTO
                SQL = SQL + MSqlStr(".") + "," + Chr(13)                                                            'IMAGEM
                SQL = SQL + "NULL" + "," + Chr(13)                                                                  'DATA_INICIAL_LIBERACAO
                SQL = SQL + "NULL" + "," + Chr(13)                                                                  'DATA_FINAL_LIBERACAO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'MODALIDADE
                SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                            'ETIQUETA_ANTI_FURTO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'REFCALORIAS
                SQL = SQL + MSqlStr("") + "," + Chr(13)                                                             'PORCAO
                SQL = SQL + MSqlStr("") + "," + Chr(13)                                                             'UNIDADE_REF
                SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                            'SOLICITA_SUPERVISOR
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'QTDE_MAXIMA_CUPOM
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'PRAZO_VALIDADE
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'TECLA_ASSOCIADA
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'UNIDADE_PORCAO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'PARTE_INTEIRA_MC
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'PARTE_DECIMAL_MC
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                              'MEDIDA_CASEIRA
                SQL = SQL + MSqlStr(TblConsPro("Descricao_Reduzida")) + ")"                                         'DESCRICAO_ETIQUETA
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Set TblConsPro = Nothing
            End If
            TblConsPdv.MoveNext
        Wend
    End If
    Set TblConsPdv = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE " + CaminhoCliente + ".TB_BDCOMUM_CTRL SET TB_BDC_PRODUTO = " + MSqlNum(Tb_BdComum_Ctrl)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando : TB_BDCOMUM_CONTROLE ...")
    DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE " + CaminhoCliente + ".TB_BDCOMUM_CONTROLE SET" + Chr(13)
    SQL = SQL + " SITUACAO_IMP = " + MSqlNum(12) + "," + Chr(13)
   'SQL = SQL + " DATA_HORA_IMP = " + DataHora + "," + Chr(13)
    SQL = SQL + " DATA_HORA_IMP = SYSDATE" + "," + Chr(13)
    SQL = SQL + " SITUACAO_APOS_IMP = " + MSqlNum(14)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    DoEvents
    Me.Hide
    '****************************************************************************************************************************
    MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub Gerar_Br500()
    Dim DataHora As String
    Dim Tb_BdComum_Ctrl As Double
    '****************************************************************************************************************************
    DataHora = "TO_DATE ('" + Format(Date, "DD/MM/YYYY") + " " + CStr(Time) + "','DD/MM/RRRR HH24:MI:SS')"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = UCase("Analisando Preços Praticados ...")
    DoEvents
    '****************************************************************************************************************************
    PB_001 (TblWorkEmp("Empresa"))
    '****************************************************************************************************************************
    SQL = "SELECT CadEmpresa.Cnpj AS Cnpj, CadEmpresa.Codigo as Codigo ,Cep.Uf AS Uf FROM CadEmpresa,Cep  WHERE CadEmpresa.Cep=Cep.Codigo AND CadEmpresa.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmitenteUF = TblCons("UF")
    CnpjEmp = TblCons("Cnpj")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A015.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A015.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = " SELECT Especie FROM CadProduto" + Chr(13)
    SQL = SQL + " GROUP BY Especie" + Chr(13)
    SQL = SQL + " ORDER BY Especie"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsEsp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEsp.EOF) Then
       TblConsEsp.MoveFirst
        While Not (TblConsEsp.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "0";                                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
            SQL = " SELECT Nome FROM CadProdutoEspecie WHERE Codigo = " + MSqlStr(TblConsEsp("Especie"))
            Set TblConsEspNome = AbreTabela.SqlSELECT(SQL)
            Print #1, "000" + TblConsEsp("Especie");                                                                        '002/005 - ESPECIE
            Print #1, "0000";                                                                                               '006/009 - SETOR
            Print #1, "0000";                                                                                               '010/013 - CLASSE
            Print #1, MLeftSt(TblConsEspNome("Nome"), 30);                                                                  '014/043 - NOME
            Print #1, "0000000000N        00"                                                                               '044/064 - FIXO
            '********************************************************************************************************************
            SQL = " SELECT Especie,Setor FROM CadProduto" + Chr(13)
            SQL = SQL + " WHERE Especie = " + MSqlStr(TblConsEsp("Especie"))
            SQL = SQL + " GROUP BY Especie,Setor" + Chr(13)
            SQL = SQL + " ORDER BY Especie,Setor"
            Set TblConsSet = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsSet.EOF) Then
               TblConsSet.MoveFirst
                While Not (TblConsSet.EOF)
                    Print #1, "0";                                                                                          '001/001 - INCLUSÃO/EXCLUSAO
                    SQL = " SELECT Nome FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TblConsSet("Setor"))
                    Set TblConsSetNome = AbreTabela.SqlSELECT(SQL)
                    Print #1, "000" + TblConsEsp("Especie");                                                                '002/005 - ESPECIE
                    Print #1, "00" + TblConsSet("Setor");                                                                   '006/009 - SETOR
                    Print #1, "0000";                                                                                       '010/013 - CLASSE
                    Print #1, MLeftSt(TblConsSetNome("Nome"), 30);                                                          '014/043 - NOME
                    Print #1, "0000000000N        00"                                                                       '044/064 - FIXO
                    Set TblConsSetNome = Nothing
                    '************************************************************************************************************
                    SQL = " SELECT Especie,Setor,Classe FROM CadProduto" + Chr(13)
                    SQL = SQL + " WHERE Especie = " + MSqlStr(TblConsEsp("Especie"))
                    SQL = SQL + " AND   Setor   = " + MSqlStr(TblConsSet("Setor"))
                    SQL = SQL + " GROUP BY Especie,Setor,Classe" + Chr(13)
                    SQL = SQL + " ORDER BY Especie,Setor,Classe"
                    Set TblConsCla = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsCla.EOF) Then
                       TblConsCla.MoveFirst
                       While Not (TblConsCla.EOF)
                            Print #1, "0";                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
                            SQL = " SELECT Nome FROM CadProdutoClasse WHERE Codigo = " + MSqlStr(TblConsCla("Classe"))
                            Set TblConsClaNome = AbreTabela.SqlSELECT(SQL)
                            Print #1, "000" + TblConsEsp("Especie");                                                        '002/005 - ESPECIE
                            Print #1, "00" + TblConsSet("Setor");                                                           '006/009 - SETOR
                            Print #1, Right(TblConsCla("Classe"), 4);                                                       '010/013 - CLASSE
                            Print #1, MLeftSt(TblConsClaNome("Nome"), 30);                                                  '014/043 - NOME
                            Print #1, "0000000000N        00"                                                               '044/064 - FIXO
                            TblConsCla.MoveNext
                        Wend
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    TblConsSet.MoveNext
                Wend
            End If
            Set TblConsSet = Nothing
            '********************************************************************************************************************
            TblConsEsp.MoveNext
        Wend
    End If
    Set TblConsEsp = Nothing
    Close
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A025.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A025.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " P.Especie AS Especie," + Chr(13)
    SQL = SQL + " P.Setor AS Setor," + Chr(13)
    SQL = SQL + " P.Classe AS Classe," + Chr(13)
    SQL = SQL + " P.Nome AS Nome," + Chr(13)
    SQL = SQL + " P.NomeReduzido AS NomeReduzido," + Chr(13)
    SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
    SQL = SQL + " P.Ean AS Ean," + Chr(13)
    SQL = SQL + " P.Ean13 AS Ean13," + Chr(13)
    SQL = SQL + " P.Departamento  AS Departamento," + Chr(13)
    SQL = SQL + " D.Aliquota AS Aliquota," + Chr(13)
    SQL = SQL + " NVL(P.CoefPreco,0) AS CoefPreco," + Chr(13)
    SQL = SQL + " V.Praticado AS Praticado " + Chr(13)
    SQL = SQL + " FROM CadProduto P, " + Chr(13)
    SQL = SQL + " CadProdutoDepartamento D," + Chr(13)
    SQL = SQL + " CadProdutoPraticado V " + Chr(13)
    SQL = SQL + " WHERE P.Departamento = D.Codigo " + Chr(13)
    SQL = SQL + " AND   P.Codigo = V.Codigo " + Chr(13)
    SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    '****************************************************************************************************************************
    If ChkMix.Value = 1 Then
        SQL = SQL + " AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY P.Codigo"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPro.EOF) Then
       TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "0";                                                                                                  '001/001 - INCLUSÃO/EXCLUSAO
            Print #1, PFormat(Left(TblConsPro("Codigo"), 5), "{##########}");                                               '002/011 - CODIGO S/DAC
            Print #1, PFormat(TblConsPro("Especie"), "{####}");                                                             '012/015 - ESPECIE
            Print #1, PFormat(TblConsPro("Setor"), "{####}");                                                               '016/019 - SETOR
            Print #1, Right(TblConsPro("Classe"), 4);                                                                       '020/023 - CLASSE
            Print #1, MLeftSt(TblConsPro("Nome"), 40);                                                                      '024/063 - NOME
            Print #1, MLeftSt(TblConsPro("NomeReduzido"), 20);                                                              '064/083 - NOME REDUZIDO
            Print #1, "000000";                                                                                             '084/089
            Print #1, MLeftSt(TblConsPro("Unidade"), 2);                                                                    '090/091 - UNIDADE
            Print #1, "0001";                                                                                               '092/095 - VENDA QUANTIDADE
            If UCase(TblConsPro("Unidade")) = "KG" Or (Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0") Or (Left(Ean13, 8) = "00000002" And Right(Ean13, 1) = "0") Then
                Print #1, "S";                                                                                              '096/096 - PESO VARIAVEL
            Else
                Print #1, "N";
            End If
            Print #1, String(219, "0");                                                                                     '097/315 - FILLER ZEROS
            Print #1, PFormat(TblConsPro("Praticado") * 100, "{##########}");                                               '316/325 - PRATICADO
            Print #1, PFormat(TblConsPro("Praticado") * TblConsPro("CoefPreco") * 100, "{##########}");                     '326/335 - PRATICADO GELADO
            Print #1, String(43, "0");                                                                                      '336/378 - FILLER ZEROS
            Print #1, Format(TblWorkEmp("Data"), "YYYYMMDD");                                                               '379/386 - DATAHOJE
            Print #1, Format(CDate(TblWorkEmp("Data")) - 1, "YYYYMMDD");                                                    '387/394 - DATAANTERIOR
            Print #1, String(122, "0");                                                                                     '395/516 - FILLER ZEROS
            Cof = "T00"
            If TblConsPro("Departamento") = "50" Then Cof = "F  "
            If TblConsPro("Departamento") = "51" Then Cof = "I  "
            If TblConsPro("Departamento") = "52" Then Cof = "N  "
            If TblConsPro("Departamento") < "50" Then Cof = "T" + PFormat(TblConsPro("Aliquota"), "{##}")
            Print #1, Cof;                                                                                                  '517/519 - TRIBUTAÇÃO
            Print #1, EmitenteUF;                                                                                           '520/521 - UF
            Print #1, String(45, "0");                                                                                      '522/566 - FILLER ZEROS
            Print #1, " ";                                                                                                  '567/567 - FILLER
            Print #1, String(6, "0");                                                                                       '568/573 - FILLER ZEROS
            If (Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0") Or (Left(Ean13, 8) = "00000002" And Right(Ean13, 1) = "0") Then
                Print #1, "1";                                                                                              '574/574 - VENDA FRANCIONADA
            Else
                Print #1, "0";
            End If
            Print #1, String(144, "0")                                                                                      '575/719 - FILLER ZEROS
            TblConsPro.MoveNext
        Wend
    End If
    Set TblConsPro = Nothing
    Close
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando : F:\SOCIR32\IMPORTAD\CAD1A090.TXT ...")
    '****************************************************************************************************************************
    Arq = "F:\SOCIR32\IMPORTAD\CAD1A090.TXT"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = "SELECT * FROM (" + Chr(13)
    SQL = SQL + "         SELECT " + Chr(13)
    SQL = SQL + "         P.Ean AS Ean," + Chr(13)
    SQL = SQL + "         P.Codigo AS Codigo" + Chr(13)
    SQL = SQL + "         FROM CadProduto P," + Chr(13)
    SQL = SQL + "         CadProdutoPraticado V " + Chr(13)
    SQL = SQL + "         WHERE P.Codigo = V.Codigo " + Chr(13)
    SQL = SQL + "         AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    SQL = SQL + "         AND   P.Ean <> '0000000000000'" + Chr(13)
    '****************************************************************************************************************************
    If ChkMix.Value = 1 Then
        SQL = SQL + "         AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + "         UNION" + Chr(13)
    SQL = SQL + "         SELECT " + Chr(13)
    SQL = SQL + "         P.Ean13 AS Ean," + Chr(13)
    SQL = SQL + "         P.Codigo AS Codigo" + Chr(13)
    SQL = SQL + "         FROM CadProduto P," + Chr(13)
    SQL = SQL + "         CadProdutoPraticado V " + Chr(13)
    SQL = SQL + "         WHERE P.Codigo = V.Codigo " + Chr(13)
    SQL = SQL + "         AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   P.Setor NOT IN (SELECT Setor FROM CompraAlmoxSetor)" + Chr(13)
    SQL = SQL + "         AND   P.Ean13 <> '0000000000000'"
    '****************************************************************************************************************************
    If ChkMix.Value = 1 Then
        SQL = SQL + "         AND   P.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + "        )" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    '****************************************************************************************************************************
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPro.EOF) Then
       TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Ean = TblConsPro("Ean")
            If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then
               Ean = Mid(Ean, 9, 4)
            End If
            Print #1, "0";                                                                                          '001/001 - INCLUSÃO/EXCLUSAO
            Print #1, PFormat(Ean, "{##############}");                                                             '002/015 - EAN
            Print #1, PFormat(Left(TblConsPro("Codigo"), 5), "{##########}");                                       '016/025 - CODIGO
            Print #1, PFormat(1, "{#######}");                                                                      '026/032 - QTD POR EAN
            Print #1, String(10, "0");                                                                              '033/042 - FILLER ZEROS
            Print #1, String(2, " ");                                                                               '043/044 - FILLER ZEROS
            Print #1, String(24, "0")                                                                               '045/068 - FILLER ZEROS
            TblConsPro.MoveNext
        Wend
    End If
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    Close
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    DoEvents
    Me.Hide
    '****************************************************************************************************************************
    MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Cancelar = True
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Unload Me
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    ServerOk = ""
    Main
End Sub

