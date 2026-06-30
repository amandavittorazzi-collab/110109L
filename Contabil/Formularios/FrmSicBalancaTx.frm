VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmSicBalancaTx 
   BorderStyle     =   0  'None
   Caption         =   "Gerador de Arquivo para Balança"
   ClientHeight    =   6885
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11595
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
   Icon            =   "FrmSicBalancaTx.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6885
   ScaleWidth      =   11595
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   6350
      Left            =   50
      TabIndex        =   0
      Top             =   400
      Width           =   11400
      Begin Threed.SSFrame FraImprimir 
         Height          =   6135
         Left            =   0
         TabIndex        =   1
         Top             =   90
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
         Begin VB.Frame FraRel 
            Height          =   4245
            Left            =   9660
            TabIndex        =   25
            Top             =   4320
            Width           =   11205
            Begin VB.CommandButton CmdSair 
               Height          =   585
               Left            =   6570
               Picture         =   "FrmSicBalancaTx.frx":08CA
               Style           =   1  'Graphical
               TabIndex        =   32
               ToolTipText     =   "Sair"
               Top             =   3090
               Width           =   2325
            End
            Begin VB.CommandButton CmdImp 
               Height          =   585
               Left            =   1920
               Picture         =   "FrmSicBalancaTx.frx":0BD4
               Style           =   1  'Graphical
               TabIndex        =   33
               ToolTipText     =   "Imprimir"
               Top             =   3090
               Width           =   2325
            End
            Begin VB.ListBox ListaSetorSelecionado 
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
               Left            =   5565
               Sorted          =   -1  'True
               TabIndex        =   29
               Top             =   525
               Width           =   4000
            End
            Begin VB.ListBox ListaSetor 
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
               Left            =   980
               Sorted          =   -1  'True
               TabIndex        =   28
               Top             =   525
               Width           =   4000
            End
            Begin VB.CommandButton CmdSetorTodos 
               BackColor       =   &H8000000D&
               Height          =   300
               Left            =   5115
               Picture         =   "FrmSicBalancaTx.frx":0EDE
               Style           =   1  'Graphical
               TabIndex        =   27
               Top             =   1035
               Width           =   350
            End
            Begin VB.CommandButton CmdSetorNenhum 
               BackColor       =   &H8000000D&
               Height          =   300
               Left            =   5115
               Picture         =   "FrmSicBalancaTx.frx":10A8
               Style           =   1  'Graphical
               TabIndex        =   26
               Top             =   1335
               Width           =   350
            End
            Begin VB.Label Label5 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SELECIONADOS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   5565
               TabIndex        =   31
               Top             =   330
               Width           =   4000
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SETOR"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   980
               TabIndex        =   30
               Top             =   330
               Width           =   4000
            End
         End
         Begin VB.CommandButton CmdBalanca 
            Caption         =   "&Chamar o Programa do Fabricante da Balança"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3465
            Left            =   5730
            Picture         =   "FrmSicBalancaTx.frx":1272
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   1980
            Width           =   5450
         End
         Begin Threed.SSFrame FraOpcao 
            Height          =   495
            Left            =   90
            TabIndex        =   11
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
               Left            =   1470
               TabIndex        =   24
               Top             =   180
               Value           =   1  'Checked
               Width           =   1785
            End
            Begin VB.CheckBox ChkSetorizado 
               Caption         =   "Setorizado"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   195
               Left            =   90
               TabIndex        =   23
               Top             =   180
               Value           =   1  'Checked
               Width           =   1395
            End
            Begin VB.TextBox TxtArqTexto 
               Height          =   285
               Left            =   5640
               TabIndex        =   20
               Top             =   150
               Width           =   5385
            End
            Begin VB.Label LblArqTexto 
               AutoSize        =   -1  'True
               Caption         =   "Caminho do Arquivo  :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   3450
               TabIndex        =   19
               Top             =   150
               Width           =   2130
            End
         End
         Begin VB.CommandButton CmdImpOK 
            Caption         =   "&Gerar Arquivo de Balança"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1700
            Left            =   200
            Picture         =   "FrmSicBalancaTx.frx":1041C
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1980
            Width           =   5450
         End
         Begin VB.CommandButton CmdImpCancel 
            Caption         =   "&Cancelar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1700
            Left            =   200
            Picture         =   "FrmSicBalancaTx.frx":10CE6
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   3730
            Width           =   5450
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   90
            Top             =   5850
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
            Left            =   105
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
            Begin VB.Frame Frame4 
               Height          =   850
               Left            =   9500
               TabIndex        =   15
               Top             =   150
               Width           =   1500
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Nutricional"
                  Height          =   255
                  Index           =   2
                  Left            =   100
                  TabIndex        =   18
                  Top             =   550
                  Width           =   1300
               End
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Receitas"
                  Height          =   255
                  Index           =   1
                  Left            =   100
                  TabIndex        =   17
                  Top             =   350
                  Value           =   1  'Checked
                  Width           =   1300
               End
               Begin VB.CheckBox ChkArquivo 
                  Caption         =   "Produtos"
                  Height          =   255
                  Index           =   0
                  Left            =   100
                  TabIndex        =   16
                  Top             =   150
                  Value           =   1  'Checked
                  Width           =   1300
               End
            End
            Begin VB.Frame Frame3 
               Height          =   850
               Left            =   8000
               TabIndex        =   8
               Top             =   150
               Width           =   1365
               Begin Threed.SSOption OptRel 
                  Height          =   255
                  Index           =   1
                  Left            =   200
                  TabIndex        =   10
                  Top             =   550
                  Width           =   1005
                  _Version        =   65536
                  _ExtentX        =   1773
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Relatório"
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
               Begin Threed.SSOption OptRel 
                  Height          =   255
                  Index           =   0
                  Left            =   200
                  TabIndex        =   9
                  Top             =   200
                  Width           =   1005
                  _Version        =   65536
                  _ExtentX        =   1773
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Arquivo"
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
            End
            Begin VB.Frame Frame2 
               Height          =   885
               Left            =   100
               TabIndex        =   3
               Top             =   150
               Width           =   7750
               Begin Threed.SSOption OptMarca 
                  Height          =   195
                  Index           =   2
                  Left            =   100
                  TabIndex        =   6
                  Top             =   630
                  Width           =   2000
                  _Version        =   65536
                  _ExtentX        =   3528
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Toledo - Redutor"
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
                  Left            =   100
                  TabIndex        =   4
                  Top             =   150
                  Width           =   2000
                  _Version        =   65536
                  _ExtentX        =   3528
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Filizola Platina -  Redutor"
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
                  Index           =   1
                  Left            =   100
                  TabIndex        =   5
                  Top             =   390
                  Width           =   2000
                  _Version        =   65536
                  _ExtentX        =   3528
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Filizola Platina - Plu"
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
                  Index           =   3
                  Left            =   2800
                  TabIndex        =   7
                  Top             =   270
                  Width           =   2100
                  _Version        =   65536
                  _ExtentX        =   3704
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Toledo - Plu S/Nutricional"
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
                  Index           =   6
                  Left            =   5500
                  TabIndex        =   34
                  Top             =   520
                  Width           =   2000
                  _Version        =   65536
                  _ExtentX        =   3528
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Filizola Smart - Plu"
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
                  Index           =   5
                  Left            =   5500
                  TabIndex        =   35
                  Top             =   270
                  Width           =   2000
                  _Version        =   65536
                  _ExtentX        =   3528
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Filizola Smart - Redutor"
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
                  Index           =   4
                  Left            =   2800
                  TabIndex        =   36
                  Top             =   520
                  Width           =   2100
                  _Version        =   65536
                  _ExtentX        =   3704
                  _ExtentY        =   344
                  _StockProps     =   78
                  Caption         =   "Toledo - Plu C/Nutricional"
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
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   405
            Left            =   195
            TabIndex        =   14
            Top             =   5550
            Width           =   11010
         End
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000002&
      Caption         =   " Gerador de Arquivo para Balança"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   250
      Left            =   0
      TabIndex        =   22
      Top             =   30
      Width           =   11595
   End
End
Attribute VB_Name = "FrmSicBalancaTx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RelRpt(16) As String
Dim RelTitulo(16) As String
Dim ArqPrg(10) As String
Dim Dba As Boolean
Dim TestaProgFabricante As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + AspTip + UsuarioOracle + AspTip
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    If Fisco = True Then CmdAjusteReg.Visible = True
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Dim FormsAberto As Form
    Dim Formulario As String
    For Tentativa = 1 To Forms.Count
        On Error Resume Next
        For A = 0 To Forms.Count
            Set FormsAberto = Forms(A)
            Formulario = UCase(Forms(A).Name)
            If Not (Left(Formulario, 3) = "MDI" Or Formulario = UCase("FrmMnuWorkemp") Or Formulario = UCase("FrmSicBalancaTx")) Then
                Unload FormsAberto
            End If
        Next A
        On Error GoTo 0
    Next Tentativa
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqTexto = UCase(WW)
    Close 1
    '****************************************************************************************************************************
    If Dba = False Then
        TxtArqTexto.Locked = True
    End If
    '****************************************************************************************************************************
    If CDate(TblWorkEmp("Data")) < CDate(Date) Or CDate(TblWorkEmp("Data")) > CDate(Date) + 1 Then
        Me.Hide
        DoEvents
        MsgBox "Selecione Data do Sistema entre " + Format(CDate(Date), "DD/MM/YYYY") + " e " + Format(CDate(Date) + 1, "DD/MM/YYYY") + "...", vbCritical, "Atenção !!!  Data Inválida"
        '************************************************************************************************************************
        SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    ArqPrg(0) = "C:\Filizola\Tsc\Tsc.Exe"
    ArqPrg(1) = "C:\Filizola\SmartEditor\SmartEditor.Exe"
    ArqPrg(2) = "C:\Arquivos de programas\Toledo\Mgv5\Mgv5.Exe"
    '****************************************************************************************************************************
    If CaminhoCliente <> "SAVEG" Then
        If TestaProgFabricante = True Then Exit Sub
        OptMarca(1).Value = True
        ChkSetorizado.Value = 0
    End If
    If TblWorkEmp("Empresa") >= "36" And TblWorkEmp("Empresa") <= "45" Then
        ChkSetorizado.Value = 0
        ChkMix.Value = 1
    End If
    CmdBalanca.Enabled = False
    '****************************************************************************************************************************
    FraRel.Left = 60
    FraRel.Top = 1300
    FraRel.Visible = False
    '****************************************************************************************************************************
    TestaProgFabricante = False
    '****************************************************************************************************************************
    SQL = "INSERT INTO CargaPdvBalUso (Usuario,Empresa) VALUES (" + MSqlStr(UsuarioOracle) + "," + MSqlStr(EmpresaFixa) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkArquivo_Click(Index As Integer)
    If Index = 0 Then
        If ChkArquivo(2).Value = 1 Then
            ChkArquivo(0).Value = 1
        End If
    End If
    If Index = 2 Then
        If ChkArquivo(2).Value = 1 Then
            ChkArquivo(0).Value = 1
        End If
    End If
End Sub
Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    If Index = 0 Or Index = 1 Then
        '************************************************************************************************************************
        If Not (UsuarioOracle = "LINNER" Or ServicoOracle = "LINNER") Then
            Dim ArqOk As Boolean
            ArqOk = False
            For A = 0 To 2
                If ArquivExiste(ArqPrg(A)) Then
                    ArqOk = True
                    Exit For
                End If
            Next A
            If UsuarioMachine = "INFO\SERGIONOTE" Then ArqOk = True
            If ArqOk = False Then
                Ms = "É necessário a existência de um dos Programas Abaixos :" + Chr(13) + Chr(13)
                For A = 0 To 2
                    Ms = Ms + ArqPrg(A) + Chr(13)
                Next A
                MsgBox Ms, vbCritical, "Atenção ! ! !"
                TestaProgFabricante = True
                '****************************************************************************************************************
                SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Unload Me
                Exit Sub
            End If
            '********************************************************************************************************************
            Arq = "C:\Filizola\Tsc\Tsc.Exe"
            If OpenFile(Arq) = True Then
                MsgBox UCase(MCenterSt(Arq, 80) + Chr(13) + Chr(13) + MCenterSt("VERIFIQUE POIS ESTA ABERTO E EM USO ...", 80)), vbCritical, "Atenção ! ! !"
                '****************************************************************************************************************
                SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Unload Me
                Exit Sub
            End If
            Arq = "C:\Filizola\SmartEditor\SmartEditor.Exe"
            If OpenFile(Arq) = True Then
                MsgBox UCase(MCenterSt(Arq, 80) + Chr(13) + Chr(13) + MCenterSt("VERIFIQUE POIS ESTA ABERTO E EM USO ...", 80)), vbCritical, "Atenção ! ! !"
                '****************************************************************************************************************
                SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Unload Me
                Exit Sub
            End If
        End If
        '************************************************************************************************************************
    End If
    ChkArquivo(2).Visible = True
    If Index = 3 Then
        ChkArquivo(2).Value = 0
        ChkArquivo(2).Visible = False
    End If
    If Index = 4 Then
        ChkArquivo(2).Value = 1
    End If
End Sub
Private Sub OptRel_Click(Index As Integer, Value As Integer)
    '****************************************************************************************************************************
    LblArqTexto.Visible = False
    TxtArqTexto.Visible = False
    If Index = 0 Then
        LblArqTexto.Visible = True
        TxtArqTexto.Visible = True
        TxtArqTexto.SetFocus
        FraRel.Visible = False
    End If
    If Index = 1 Then
        FraRel.Visible = True
        CarregaSetor
    End If
End Sub
Private Sub TxtArqTexto_GotFocus()
    TxtArqTexto.SelStart = 0
    TxtArqTexto.SelLength = Len(TxtArqTexto)
    TxtArqTexto.BackColor = &H80000016
End Sub
Private Sub TxtArqTexto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqTexto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqTexto_LostFocus()
    TxtArqTexto.BackColor = &H80000005
    '****************************************************************************************************************************
    If Right(TxtArqTexto, 1) <> "\" Then TxtArqTexto = TxtArqTexto + "\"
    Open CaminhoRelatorio + Mid(Me.Name, 4) + ".TXT" For Output As #1
    Print #1, TxtArqTexto
    Close 1
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If TxtArqTexto = "" Then TxtArqTexto.SetFocus: Exit Sub
    If Mid(TxtArqTexto, 2, 2) <> ":\" Then TxtArqTexto.SetFocus: Exit Sub
    Arq = TxtArqTexto
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    CmdBalanca.Enabled = False
    Dim CodProd As String
    Dim NOk(2)  As Boolean
    '****************************************************************************************************************************
    LblDisp.Caption = "Aguarde ...."
    DoEvents
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqTexto
    Close 1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* FILIZOLA *********************************************************************
    '****************************************************************************************************************************
    If OptRel(0).Value = True And Not (OptMarca(2) = True Or OptMarca(3) = True Or OptMarca(4) = True) Then
        '************************************************************************************************************************
        SQL = "UPDATE SicFlagPreco SET "
        SQL = SQL + " Balanca = " + MSqlStr("X")
        SQL = SQL + " WHERE "
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If ChkArquivo(0).Value = 1 Then
            Open TxtArqTexto + "CADTXT.TXT" For Output As #1
            Open TxtArqTexto + "SETORTXT.TXT" For Output As #2
        End If
        If ChkArquivo(1).Value = 1 Then
            Open TxtArqTexto + "REC_ASS.TXT" For Output As #3
        End If
        If ChkArquivo(2).Value = 1 Then
            Open TxtArqTexto + "NUTRI.TXT" For Output As #4
        End If
        If ChkArquivo(0).Value = 1 Then
            '********************************************************************************************************************
            SQL = "DROP TABLE " + UsuarioOracle + ".FiltroTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + UsuarioOracle + ".FiltroTmp" + Chr(13)
            SQL = SQL + " NOLOGGING"
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + "  /*+ APPEND */ " + Chr(13)
            SQL = SQL + " Codigo AS Produto" + Chr(13)
            SQL = SQL + " FROM CadProduto" + Chr(13)
            SQL = SQL + " WHERE (SUBSTR(Ean,1,8) = " + MSqlStr("00000002") + " AND SUBSTR(Ean,13,1) = " + MSqlStr("0") + ")" + Chr(13)
            SQL = SQL + " OR    (SUBSTR(Ean13,1,8) = " + MSqlStr("00000002") + " AND SUBSTR(Ean13,13,1) = " + MSqlStr("0") + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CadProduto.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " CadProduto.Setor AS Setor," + Chr(13)
            SQL = SQL + " CadProduto.Nome AS Nome," + Chr(13)
            SQL = SQL + " CadProduto.Unidade AS Unidade," + Chr(13)
            SQL = SQL + " CadProduto.Ean AS Ean," + Chr(13)
            SQL = SQL + " CadProduto.Ean13 AS Ean13," + Chr(13)
            SQL = SQL + " CadProdutoCusto.Praticado AS Praticado," + Chr(13)
            SQL = SQL + " CadProdutoValidade.Validade AS Validade," + Chr(13)
            SQL = SQL + " CadProdutoSetor.Nome AS NomeSetor"
            SQL = SQL + " FROM CadProduto, " + Chr(13)
            SQL = SQL + " CadProdutoCusto, " + Chr(13)
            SQL = SQL + " CadProdutoValidade, " + Chr(13)
            SQL = SQL + " CadProdutoSetor " + Chr(13)
            SQL = SQL + " WHERE CadProduto.Codigo = CadProdutoCusto.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Codigo = CadProdutoValidade.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Setor = CadProdutoSetor.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Codigo IN (SELECT Produto FROM  " + UsuarioOracle + ".FiltroTmp)"
            SQL = SQL + " AND   CadProdutoCusto.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   CadProdutoValidade.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   CadProdutoCusto.Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            '********************************************************************************************************************
            If ChkMix.Value = 1 Then
                SQL = SQL + " AND   CadProduto.Codigo IN (SELECT Codigo FROM CadProdutoMix WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Mix = 'X')" + Chr(13)
            End If
            '********************************************************************************************************************
            SQL = SQL + " ORDER BY CadProduto.Nome,CadProduto.Codigo,CadProdutoCusto.Data DESC"
            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
            Ac = ""
            While Not (TblConsPro.EOF)
                '****************************************************************************************************************
                If ChkSetorizado.Value = 1 Then
                    PreSetor = TblConsPro("NomeSetor")
                Else
                    If TblWorkEmp("Empresa") >= "36" And TblWorkEmp("Empresa") <= "45" Then
                        PreSetor = "GERAL"
                    Else
                        PreSetor = "VERDURAS"
                    End If
                End If
                '****************************************************************************************************************
                ProRedutor = Left(TblConsPro("Codigo"), 5)
                CodProd = TblConsPro("Codigo")
                If Ac <> ProRedutor Then
                    Ac = ProRedutor
                    ProNome = TblConsPro("Nome")
                    ProUnidade = MNull(TblConsPro("Unidade"))
                    If ProUnidade = "" Then ProUnidade = "kg"
                    ProEan13 = TblConsPro("Ean13")
                    If MVal(ProEan13) = 0 Then
                        ProEan13 = TblConsPro("Ean")
                    End If
                    ProPlu = Mid(TblConsPro("Ean13"), 9, 4)
                    If MVal(ProPlu) = 0 Then
                        ProPlu = Mid(TblConsPro("Ean"), 9, 4)
                    End If
                    '************************************************************************************************************
                    LblDisp.Caption = Left(ProNome + Space(50), 50)
                    DoEvents
                    '************************************************************************************************************
                    ProPraticado = VerificarPrecoVenda(CodProd, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
                    '************************************************************************************************************
                    If ProPraticado > 0 And ((Left(TblConsPro("Ean"), 8) = "00000002" And Mid(TblConsPro("Ean"), 13, 1) = "0") Or (Left(TblConsPro("Ean13"), 8) = "00000002" And Mid(TblConsPro("Ean13"), 13, 1) = "0")) Then
                        ProValidade = MVal(TblConsPro("Validade"))
                        If IsNull(ProValidade) Then ProValidade = 0
                        ProdutoNome = ""
                        For A = 1 To Len(ProNome)
                            If Mid(ProNome, A, 1) >= " " And Mid(ProNome, A, 1) <= "Z" Then ProdutoNome = ProdutoNome + Mid(ProNome, A, 1)
                            If Mid(ProNome, A, 1) >= "a" And Mid(ProNome, A, 1) <= "z" Then ProdutoNome = ProdutoNome + Mid(ProNome, A, 1)
                        Next A
                        If Len(ProdutoNome) <> 0 Then
                            ProNome = Left(ProdutoNome + String(40, " "), 40)
                            If OptMarca(0) = True Or OptMarca(5) = True Then
                                Print #1, "0" + ProRedutor;                                                                      '001/006 REDUTOR
                            End If
                            If OptMarca(1) = True Or OptMarca(6) = True Then
                                Print #1, "00" + ProPlu;                                                                         '001/006 REDUTOR
                            End If
                            If UCase(ProUnidade) <> "UN" Then
                                Print #1, "P";                                                                                   '007/007 PESO
                            Else
                                Print #1, "U";                                                                                   '007/007 UNIDADE
                            End If
                            Print #1, Left(ProNome + Space(22), 22);                                                             '008/029 NOME
                            MascTip = "#######": MascCpo = ProPraticado * 100: Mascara
                            Print #1, MascRet;                                                                                   '030/036 PRATICADO
                            MascTip = "###": MascCpo = ProValidade: Mascara
                            Print #1, MascRet                                                                                    '037/039 VALIDADE
                            '****************************************************************************************************
                            Print #2, Left(PreSetor + Space(12), 12);                                                            '001/012 SETOR
                            If OptMarca(0) = True Or OptMarca(5) = True Then
                                Print #2, "0" + ProRedutor;                                                                      '013/018 REDUTOR
                            End If
                            If OptMarca(1) = True Or OptMarca(6) = True Then
                                Print #2, "00" + ProPlu;                                                                         '013/018 REDUTOR
                            End If
                            Print #2, ProPlu;                                                                                    '019/022 PLU
                            Print #2, "000"                                                                                      '023/025 FIXO
                            '****************************************************************************************************
                        End If
                    End If
                End If
                TblConsPro.MoveNext
            Wend
            Print #1, "999999";                                                                                                  '001/006 REDUTOR
            Print #1, "U";                                                                                                       '007/007 UNIDADE
            Print #1, Left("FIM DE ARQUIVO" + Space(22), 22);                                                                    '008/029 NOME
            MascTip = "#######": MascCpo = 1: Mascara
            Print #1, MascRet;                                                                                                   '030/036 PRATICADO
            MascTip = "###": MascCpo = 0: Mascara
            Print #1, MascRet                                                                                                    '037/039 VALIDADE
            '********************************************************************************************************************
            Set TblConsPro = Nothing
        End If
        If ChkArquivo(1).Value = 1 Then
            SQL = "SELECT CadProduto.Setor AS Setor," + Chr(13)
            SQL = SQL + " CadProdutoSetor.Nome AS NomeSetor," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha1 AS Linha1," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha2 AS Linha2," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha3 AS Linha3," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha4 AS Linha4," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha5 AS Linha5," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha6 AS Linha6," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha7 AS Linha7," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha8 AS Linha8," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha9 AS Linha9," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha10 AS Linha10," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha11 AS Linha11," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha12 AS Linha12," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha13 AS Linha13," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha14 AS Linha14," + Chr(13)
            SQL = SQL + " CadProdutoReceita.Linha15 AS Linha15" + Chr(13)
            SQL = SQL + " FROM  CadProduto,CadProdutoSetor,CadProdutoReceita " + Chr(13)
            SQL = SQL + " WHERE CadProduto.Codigo= CadProdutoReceita.Codigo" + Chr(13)
            SQL = SQL + " AND   CadProdutoSetor.Codigo= CadProduto.Setor" + Chr(13)
            SQL = SQL + " AND   CadProdutoReceita.Codigo IN (SELECT Produto FROM  " + UsuarioOracle + ".FiltroTmp)" + Chr(13)
            SQL = SQL + " AND   CadProdutoReceita.NaoEnviar IS NULL"
            Set TblConsReceita = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsReceita.EOF) Then
                TblConsReceita.MoveFirst
                While Not (TblConsReceita.EOF)
                    If Len(Trim(TblConsReceita("Linha1"))) <> 0 Then
                        '********************************************************************************************************
                        LblDisp.Caption = "Gerando Receita para " + TblConsReceita("Codigo")
                        DoEvents
                        '********************************************************************************************************
                        SQL = ""
                        '********************************************************************************************************
                        If ChkSetorizado.Value = 1 Then
                            PreSetor = TblConsReceita("NomeSetor")
                        Else
                            If TblWorkEmp("Empresa") >= "36" And TblWorkEmp("Empresa") <= "45" Then
                                PreSetor = "GERAL"
                            Else
                                PreSetor = "VERDURAS"
                            End If
                        End If
                        '********************************************************************************************************
                        Print #3, Left(PreSetor + Space(12), 12);                                                                '001/012 SETOR
                        If OptMarca(0) = True Or OptMarca(5) = True Then
                            Print #3, "0" + Left(TblConsReceita("Codigo"), 5);                                                   '013/018 PLU
                            Print #3, "0" + Left(TblConsReceita("Codigo"), 5);                                                   '019/024 COD.RECEITA
                        End If
                        If OptMarca(1) = True Or OptMarca(6) = True Then
                            SQL = "SELECT " + Chr(13)
                            SQL = SQL + " Ean, " + Chr(13)
                            SQL = SQL + " Ean13 " + Chr(13)
                            SQL = SQL + " FROM  CadProduto " + Chr(13)
                            SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsReceita("Codigo")) + Chr(13)
                            Set TblConsPlu = AbreTabela.SqlSELECT(SQL)
                            ProPlu = Mid(TblConsPlu("Ean13"), 9, 4)
                            If MVal(ProPlu) = 0 Then
                                ProPlu = Mid(TblConsPlu("Ean"), 9, 4)
                            End If
                            Set TblConsPlu = Nothing
                            Print #3, "00" + ProPlu;                                                                             '013/018 PLU
                            Print #3, "00" + ProPlu;                                                                             '019/024 COD.RECEITA
                        End If
                        ProReceita = ""
                        If Not (IsNull(TblConsReceita("Linha1"))) Then ProReceita = ProReceita + TblConsReceita("Linha1")
                        If Not (IsNull(TblConsReceita("Linha2"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha2")
                        If Not (IsNull(TblConsReceita("Linha3"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha3")
                        If Not (IsNull(TblConsReceita("Linha4"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha4")
                        If Not (IsNull(TblConsReceita("Linha5"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha5")
                        If Not (IsNull(TblConsReceita("Linha6"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha6")
                        If Not (IsNull(TblConsReceita("Linha7"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha7")
                        If Not (IsNull(TblConsReceita("Linha8"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha8")
                        If Not (IsNull(TblConsReceita("Linha9"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha9")
                        If Not (IsNull(TblConsReceita("Linha10"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha10")
                        If Not (IsNull(TblConsReceita("Linha11"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha11")
                        If Not (IsNull(TblConsReceita("Linha12"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha12")
                        If Not (IsNull(TblConsReceita("Linha13"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha13")
                        If Not (IsNull(TblConsReceita("Linha14"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha14")
                        If Not (IsNull(TblConsReceita("Linha15"))) Then ProReceita = ProReceita + vbCrLf + TblConsReceita("Linha15")
                        Cpo = ProReceita
                        Print #3, Cpo; "@"
                    End If
                    TblConsReceita.MoveNext
                Wend
            End If
            Set TblConsReceita = Nothing
        End If
        If ChkArquivo(2).Value = 1 Then
            SQL = "SELECT * FROM CadProdutoReceita " + Chr(13)
            SQL = SQL + " WHERE Codigo IN (SELECT Produto FROM  " + UsuarioOracle + ".FiltroTmp)" + Chr(13)
            SQL = SQL + " AND   NaoEnviar IS NULL"
            Set TblConsReceita = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsReceita.EOF) Then
                TblConsReceita.MoveFirst
                While Not (TblConsReceita.EOF)
                    If Not (IsNull(TblConsReceita("Porcao"))) Then
                        If Trim(TblConsReceita("Porcao")) <> "" Then
                            '****************************************************************************************************
                            LblDisp.Caption = "Gerando Nutricional para " + TblConsReceita("Codigo")
                            DoEvents
                            '****************************************************************************************************
                            '********************* PLATINA **********************************************************************
                            '****************************************************************************************************
                            If OptMarca(0) = True Or OptMarca(1) = True Then
                                If OptMarca(0) = True Or OptMarca(5) = True Then
                                    Print #4, MFormat(Left(TblConsReceita("Codigo"), 6), "######");
                                Else
                                    SQL = "SELECT " + Chr(13)
                                    SQL = SQL + " Ean," + Chr(13)
                                    SQL = SQL + " Ean13 " + Chr(13)
                                    SQL = SQL + " FROM  CadProduto " + Chr(13)
                                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsReceita("Codigo")) + Chr(13)
                                    Set TblConsPlu = AbreTabela.SqlSELECT(SQL)
                                    ProPlu = Mid(TblConsPlu("Ean13"), 9, 4)
                                    If MVal(ProPlu) = 0 Then
                                        ProPlu = Mid(TblConsPlu("Ean"), 9, 4)
                                    End If
                                    Set TblConsPlu = Nothing
                                    Print #4, "00" + ProPlu;
                                End If
                                Print #4, Left(TblConsReceita("Porcao") + Space(35), 35);
                                Print #4, MFormat(TblConsReceita("VrCalorico"), "#####");
                                Print #4, MFormat(TblConsReceita("VdCalorico"), "####");
                                Print #4, MFormat(TblConsReceita("Carboidrato"), "#####");
                                Print #4, MFormat(TblConsReceita("VdCarboidrato"), "####");
                                Print #4, MFormat(TblConsReceita("Proteina"), "#####");
                                Print #4, MFormat(TblConsReceita("VdProteina"), "####");
                                Print #4, MFormat(TblConsReceita("Gordura") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGordura"), "####");
                                Print #4, MFormat(TblConsReceita("GorduraSaturada") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGorduraSaturada"), "####");
                                Print #4, MFormat(TblConsReceita("GorduraTrans") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGorduraTrans"), "####");
                                Print #4, MFormat(TblConsReceita("FibraAlimentar"), "#####");
                                Print #4, MFormat(TblConsReceita("VdFibraAlimentar"), "####");
                                Print #4, MFormat(TblConsReceita("Calcio") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdCalcio"), "####");
                                Print #4, MFormat(Fix((CDbl(TblConsReceita("Ferro")) * 10) + 0.5), "#####");
                                Print #4, MFormat(TblConsReceita("VdFerro"), "####");
                                Print #4, MFormat(TblConsReceita("Sodio"), "#####");
                                Print #4, MFormat(TblConsReceita("VdSodio"), "####")
                            End If
                            '****************************************************************************************************
                            '********************* SMART ************************************************************************
                            '****************************************************************************************************
                            If OptMarca(5) = True Or OptMarca(6) = True Then
                                If OptMarca(5) = True Then
                                    Print #4, MFormat(Left(TblConsReceita("Codigo"), 6), "######");
                                Else
                                    SQL = "SELECT " + Chr(13)
                                    SQL = SQL + " Ean," + Chr(13)
                                    SQL = SQL + " Ean13 " + Chr(13)
                                    SQL = SQL + " FROM  CadProduto " + Chr(13)
                                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsReceita("Codigo")) + Chr(13)
                                    Set TblConsPlu = AbreTabela.SqlSELECT(SQL)
                                    ProPlu = Mid(TblConsPlu("Ean13"), 9, 4)
                                    If MVal(ProPlu) = 0 Then
                                        ProPlu = Mid(TblConsPlu("Ean"), 9, 4)
                                    End If
                                    Set TblConsPlu = Nothing
                                    Print #4, "00" + ProPlu;
                                End If
                                Print #4, Left(TblConsReceita("Porcao") + Space(35), 35);
                                Print #4, MFormat(TblConsReceita("VrCalorico") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdCalorico") * 10, "####");
                                Print #4, MFormat(TblConsReceita("Carboidrato") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdCarboidrato") * 10, "####");
                                Print #4, MFormat(TblConsReceita("Proteina") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdProteina") * 10, "####");
                                Print #4, MFormat(TblConsReceita("Gordura") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGordura") * 10, "####");
                                Print #4, MFormat(TblConsReceita("GorduraSaturada") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGorduraSaturada") * 10, "####");
                                Print #4, MFormat(TblConsReceita("GorduraTrans") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdGorduraTrans") * 10, "####");
                                Print #4, MFormat(TblConsReceita("FibraAlimentar") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdFibraAlimentar") * 10, "####");
                                Print #4, "*****";                                                                               'CALCIO
                                Print #4, "****";                                                                                'VDCALCIO
                                Print #4, "*****";                                                                               'FERRO
                                Print #4, "****";                                                                                'VDFERRO
                                Print #4, MFormat(TblConsReceita("Sodio") * 10, "#####");
                                Print #4, MFormat(TblConsReceita("VdSodio") * 10, "####")
                            End If
                        End If
                    End If
                    TblConsReceita.MoveNext
                Wend
            End If
        End If
        Close #1
        Close #2
        Close #3
        Close #4
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        LblDisp.Caption = ""
        '************************************************************************************************************************
        Me.Hide
        MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
        '************************************************************************************************************************
        For A = 0 To 2
            If ArquivExiste(ArqPrg(A)) Then
                RetVal = Shell(ArqPrg(A), vbMaximizedFocus)
                Exit For
            End If
        Next A
        Close
        '************************************************************************************************************************
        SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        End
        Unload Me
    End If
    '****************************************************************************************************************************
    '********************************************* TOLEDO ***********************************************************************
    '****************************************************************************************************************************
    If OptRel(0).Value = True And (OptMarca(2) = True Or OptMarca(3) = True Or OptMarca(4) = True) Then
        '************************************************************************************************************************
        SQL = "UPDATE SicFlagPreco SET "
        SQL = SQL + " Balanca = " + MSqlStr("X")
        SQL = SQL + " WHERE "
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Arq = TxtArqTexto + "PADRAO.TXT"
        Open Arq For Output As #1
        Print #1, "03"
        Close 1
        '************************************************************************************************************************
        If ChkArquivo(0).Value = 1 Then
            If OptMarca(4).Value = False Then
                Arq = TxtArqTexto + "TXITENS.TXT"
            Else
                Arq = TxtArqTexto + "ITENSMGV.TXT"
            End If
            Open Arq For Output As #1
            '********************************************************************************************************************
            If ChkArquivo(1).Value = 1 Then
               Arq = TxtArqTexto + "TXINFO.TXT"
               Open Arq For Output As #2
               If ChkArquivo(2).Value = 1 Then
                  Arq = TxtArqTexto + "INFNUTRI.TXT"
                  Open Arq For Output As #3
               End If
            End If
            '********************************************************************************************************************
            SQL = "DROP TABLE " + UsuarioOracle + ".FiltroTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + UsuarioOracle + ".FiltroTmp" + Chr(13)
            SQL = SQL + " NOLOGGING"
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + "  /*+ APPEND */ " + Chr(13)
            SQL = SQL + " Codigo AS Produto " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " CadProduto " + Chr(13)
            SQL = SQL + " WHERE (SUBSTR(Ean,1,8) = " + MSqlStr("00000002") + " AND " + " SUBSTR(Ean,13,1) = " + MSqlStr("0") + ")" + Chr(13)
            SQL = SQL + " OR    (SUBSTR(Ean13,1,8) = " + MSqlStr("00000002") + " AND " + " SUBSTR(Ean13,13,1) = " + MSqlStr("0") + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CadProduto.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " CadProduto.Setor AS Setor," + Chr(13)
            SQL = SQL + " CadProduto.Nome AS Nome," + Chr(13)
            SQL = SQL + " CadProduto.Unidade AS Unidade," + Chr(13)
            SQL = SQL + " CadProduto.Ean AS Ean," + Chr(13)
            SQL = SQL + " CadProduto.Ean13 AS Ean13," + Chr(13)
            SQL = SQL + " CadProdutoCusto.Praticado AS Praticado," + Chr(13)
            SQL = SQL + " CadProdutoValidade.Validade AS Validade," + Chr(13)
            SQL = SQL + " CadProdutoSetor.Nome AS NomeSetor"
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " CadProduto, " + Chr(13)
            SQL = SQL + " CadProdutoCusto, " + Chr(13)
            SQL = SQL + " CadProdutoValidade, " + Chr(13)
            SQL = SQL + " CadProdutoSetor " + Chr(13)
            SQL = SQL + " WHERE CadProduto.Codigo = CadProdutoCusto.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Codigo = CadProdutoValidade.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Setor = CadProdutoSetor.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Codigo IN (SELECT Produto FROM  " + UsuarioOracle + ".FiltroTmp)"
            SQL = SQL + " AND   CadProdutoCusto.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   CadProdutoValidade.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   CadProdutoCusto.Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " ORDER BY CadProduto.Nome,CadProduto.Codigo,CadProdutoCusto.Data DESC"
            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
            Ac = ""
            While Not (TblConsPro.EOF)
                '****************************************************************************************************************
                If ChkSetorizado.Value = 1 Then
                    PreSetor = TblConsPro("NomeSetor")
                Else
                    PreSetor = "VERDURAS"
                End If
                '****************************************************************************************************************
                ProRedutor = "0" + Left(TblConsPro("Codigo"), 5)
                CodProd = TblConsPro("Codigo")
                If Ac <> ProRedutor Then
                    Ac = ProRedutor
                    ProNome = TblConsPro("Nome")
                    ProUnidade = MNull(TblConsPro("Unidade"))
                    Validade = TblConsPro("Validade")
                    ProEan13 = TblConsPro("Ean13")
                    If MVal(ProEan13) = 0 Then
                        ProEan13 = TblConsPro("Ean")
                    End If
                    ProPlu = "00" + Mid(TblConsPro("Ean13"), 9, 4)
                    If MVal(ProPlu) = 0 Then
                        ProPlu = "00" + Mid(TblConsPro("Ean"), 9, 4)
                    End If
                    Setor = TblConsPro("Setor")
                    '************************************************************************************************************
                    LblDisp.Caption = Left(ProNome + Space(50), 50)
                    DoEvents
                    '************************************************************************************************************
                    ProPraticado = VerificarPrecoVenda(CodProd, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
                    '************************************************************************************************************
                    If ProPraticado > 0 And ((Left(TblConsPro("Ean"), 8) = "00000002" And Mid(TblConsPro("Ean"), 13, 1) = "0") Or (Left(TblConsPro("Ean13"), 8) = "00000002" And Mid(TblConsPro("Ean13"), 13, 1) = "0")) Then
                        ProValidade = MVal(TblConsPro("Validade"))
                        If IsNull(ProValidade) Then ProValidade = 0
                        ProdutoNome = ""
                        For A = 1 To Len(ProNome)
                            If Mid(ProNome, A, 1) >= " " And Mid(ProNome, A, 1) <= "Z" Then ProdutoNome = ProdutoNome + Mid(ProNome, A, 1)
                            If Mid(ProNome, A, 1) >= " " And Mid(ProNome, A, 1) <= "z" Then ProdutoNome = ProdutoNome + Mid(ProNome, A, 1)
                        Next A
                        If Len(ProdutoNome) <> 0 Then
                            ProdutoNome = Left(ProdutoNome + String(50, " "), 50)
                            If OptMarca(4).Value = False Then
                                '****************************************************************************************************
                                Print #1, "04";                                                                                  '001/002 DEPARTAMENTO
                                Print #1, "03";                                                                                  '003/004 PADRÃO
                                If UCase(ProUnidade) <> "UN" Then Print #1, "0";                                                 '005/005 UNIDADE
                                If UCase(ProUnidade) = "UN" Then Print #1, "1";
                                If OptMarca(2) = True Then
                                    Print #1, MFormat(ProRedutor, "######");                                                     '006/011 REDUTOR
                                Else
                                    Print #1, MFormat(ProPlu, "######");                                                         '006/011 PLU
                                End If
                                Print #1, MFormat(ProPraticado * 100, "######");                                                 '012/017 PRATICADO
                                Print #1, MFormat(Validade, "###");                                                              '018/020 VALIDADE
                                Cpo = MChrDos(ProNome, True)
                                Print #1, Left(Cpo + Space(50), 50)                                                              '021/070 DESCRIÇÃO
                                '****************************************************************************************************
                            Else
                                Print #1, "04";                                                                                  '001/002 DEPARTAMENTO
                                If UCase(ProUnidade) <> "UN" Then Print #1, "0";                                                 '003/003 UNIDADE
                                If UCase(ProUnidade) = "UN" Then Print #1, "1";
                                Print #1, MFormat(ProPlu, "######");                                                             '004/009 PLU
                                Print #1, MFormat(ProPraticado * 100, "######");                                                 '010/015 PRATICADO
                                Print #1, MFormat(Validade, "###");                                                              '016/018 VALIDADE
                                Cpo = MChrDos(ProNome, True)
                                Print #1, Left(Cpo + Space(50), 50);                                                             '019/068 DESCRIÇÃO
                                Print #1, MFormat(ProPlu, "######");                                                             '069/074 PLU
                                Print #1, "000";                                                                                 '075/077 IMAGEM
                                Print #1, MFormat(ProPlu, "####");                                                               '078/081 PLU/COD.NUTRICIONAL
                                Print #1, "1";                                                                                   '082/082 IMPRIMIR DATA VALIDADE
                                Print #1, "1";                                                                                   '083/083 IMPRIMIR DATA PESAGEM
                                Print #1, "0000";                                                                                '084/087 FONECEDOR
                                Print #1, Space(12);                                                                             '088/099 LOTE
                                Print #1, Space(11);                                                                             '100/110 CODIGO ESPECIAL
                                Print #1, " ";                                                                                   '111/111 VERSAO
                                Print #1, "  "                                                                                   '112/113 RESERVA TOLEDO
                            End If
                            If ChkArquivo(1).Value = 1 Then
                                '************************************************************************************************
                                '***************** RECEITAS *********************************************************************
                                '************************************************************************************************
                                If OptMarca(2) = True Then
                                    Print #2, MFormat(ProRedutor, "######");                                                     '001/006 REDUTOR
                                Else
                                    Print #2, MFormat(ProPlu, "######");                                                         '001/006 PLU
                                End If
                                Print #2, Space(100);                                                                            '007/106 FILLES
                                SQL = "SELECT * FROM CadProdutoReceita WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
                                SQL = SQL + " AND   NaoEnviar IS NULL"
                                Set TblConsProRec = AbreTabela.SqlSELECT(SQL)
                                If TblConsProRec.EOF Then
                                    Receita = ""
                                Else
                                    Receita = ""
                                    For AA = 1 To 15
                                        Receita = Receita + MNull(TblConsProRec("Linha" + CStr(AA))) + " "
                                    Next AA
                                    Receita = Trim(Receita)
                                End If
                                Set TblConsProRec = Nothing
                                Print #2, Left(Receita + Space(840), 840)                                                        '107/946 RECEITA
                            End If
                            If ChkArquivo(2).Value = 1 Then
                                '************************************************************************************************
                                '***************** NUTRICIONAL ******************************************************************
                                '************************************************************************************************
                                SQL = "SELECT * FROM CadProdutoReceita WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
                                SQL = SQL + " AND   NaoEnviar IS NULL"
                                Set TblConsReceita = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsReceita.EOF) Then
                                    '********************************************************************************************
                                    NOk(0) = False
                                    NOk(1) = False
                                    NOk(2) = False
                                    Nutr = "N"                                                                                   '001/001 NUTRICIONAL
                                    If OptMarca(2) = True Then
                                        Nutr = Nutr + MFormat(ProRedutor, "######")                                              '002/007 REDUTOR
                                    Else
                                        Nutr = Nutr + MFormat(ProPlu, "######")                                                  '002/007 PLU
                                    End If
                                    Nutr = Nutr + "0"                                                                            '008/008 RESERVADO
                                    Nutr = Nutr + MFormat(MLeft(TblConsReceita("Porcao"), "-"), "###")                           '009/011 QUANTIDADE
                                    If InStr(TblConsReceita("Porcao"), "g-") <> 0 Then Nutr = Nutr + "0": NOk(0) = True          '012/012 UNIDADE
                                    If InStr(TblConsReceita("Porcao"), "ml-") <> 0 Then Nutr = Nutr + "1": NOk(0) = True
                                    If InStr(TblConsReceita("Porcao"), "un-") <> 0 Then Nutr = Nutr + "2": NOk(0) = True
                                    Nutr = Nutr + MFormat(MRight(TblConsReceita("Porcao"), "-"), "##")                           '013/014 INTEIRO DA MEDIDA CASEIRA
                                    If InStr(TblConsReceita("Porcao"), ",0") <> 0 Then Nutr = Nutr + "0": NOk(1) = True          '015/015 FRAÇÃO DA MEDIDA CASEIRA
                                    If InStr(TblConsReceita("Porcao"), ",1/4") <> 0 Then Nutr = Nutr + "1": NOk(1) = True
                                    If InStr(TblConsReceita("Porcao"), ",1/3") <> 0 Then Nutr = Nutr + "2": NOk(1) = True
                                    If InStr(TblConsReceita("Porcao"), ",1/2") <> 0 Then Nutr = Nutr + "3": NOk(1) = True
                                    If InStr(TblConsReceita("Porcao"), ",2/3") <> 0 Then Nutr = Nutr + "4": NOk(1) = True
                                    If InStr(TblConsReceita("Porcao"), ",3/4") <> 0 Then Nutr = Nutr + "5": NOk(1) = True        '016/017 MEDIDA CASEIRA
                                    If InStr(TblConsReceita("Porcao"), "[Colher Sopa]") <> 0 Then Nutr = Nutr + "00": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Colher Café]") <> 0 Then Nutr = Nutr + "01": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Colher Chá]") <> 0 Then Nutr = Nutr + "02": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Xícara]") <> 0 Then Nutr = Nutr + "03": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[De Xícara]") <> 0 Then Nutr = Nutr + "04": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Unidade]") <> 0 Then Nutr = Nutr + "05": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Pacote]") <> 0 Then Nutr = Nutr + "06": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Fatia]") <> 0 Then Nutr = Nutr + "07": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Fatia Fina]") <> 0 Then Nutr = Nutr + "08": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Pedaço]") <> 0 Then Nutr = Nutr + "09": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Folha]") <> 0 Then Nutr = Nutr + "10": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Pão]") <> 0 Then Nutr = Nutr + "11": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Biscoito]") <> 0 Then Nutr = Nutr + "12": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Bisnaguinha]") <> 0 Then Nutr = Nutr + "13": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Disco]") <> 0 Then Nutr = Nutr + "14": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Copo]") <> 0 Then Nutr = Nutr + "15": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Porção]") <> 0 Then Nutr = Nutr + "16": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Tablete]") <> 0 Then Nutr = Nutr + "17": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Sache]") <> 0 Then Nutr = Nutr + "18": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Almôndega]") <> 0 Then Nutr = Nutr + "19": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Bife]") <> 0 Then Nutr = Nutr + "20": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Filé]") <> 0 Then Nutr = Nutr + "21": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Concha]") <> 0 Then Nutr = Nutr + "22": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Bala]") <> 0 Then Nutr = Nutr + "23": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Prato Fundo]") <> 0 Then Nutr = Nutr + "24": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Pitada]") <> 0 Then Nutr = Nutr + "25": NOk(2) = True
                                    If InStr(TblConsReceita("Porcao"), "[Lata]") <> 0 Then Nutr = Nutr + "26": NOk(2) = True
                                    Nutr = Nutr + MFormat(TblConsReceita("VrCalorico"), "####")                                  '018/021 VRCALORICO
                                    Nutr = Nutr + MFormat(TblConsReceita("Carboidrato") * 10, "####")                            '022/025 CARBOIDRATO
                                    Nutr = Nutr + MFormat(TblConsReceita("Proteina") * 10, "###")                                '025/028 PROTEINA
                                    Nutr = Nutr + MFormat(TblConsReceita("Gordura") * 10, "###")                                 '028/031 GORDURA
                                    Nutr = Nutr + MFormat(TblConsReceita("GorduraSaturada") * 10, "###")                         '032/034 GORDURASATURADA
                                    Nutr = Nutr + MFormat(TblConsReceita("GorduraTrans") * 10, "###")                            '035/037 GORDURATRANS
                                    Nutr = Nutr + MFormat(TblConsReceita("FibraAlimentar") * 10, "###")                          '038/040 FIBRAALIMENTAR
                                    Nutr = Nutr + MFormat(TblConsReceita("Sodio") * 10, "#####")                                 '041/045 SODIO
                                    If NOk(0) = True And NOk(1) = True And NOk(2) = True Then
                                        Print #3, Nutr
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
                TblConsPro.MoveNext
            Wend
            '********************************************************************************************************************
            Set TblConsPro = Nothing
        End If
        Close
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        LblDisp.Caption = ""
        '************************************************************************************************************************
        Me.Hide
        MsgBox "GERADO COM SUCESSO...", vbInformation, "Atenção !!!"
        '************************************************************************************************************************
        For A = 0 To 2
            If ArquivExiste(ArqPrg(A)) Then
                RetVal = Shell(ArqPrg(A), vbMaximizedFocus)
                Exit For
            End If
        Next A
        Close
        '************************************************************************************************************************
        SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        End
        Unload Me
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'************************************************* SETOR ************************************************************************
'********************************************************************************************************************************
Private Sub CarregaSetor()
    '****************************************************************************************************************************
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadProdutoSetor " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Setor FROM CadProduto" + Chr(13)
    SQL = SQL + "            WHERE (LPAD(Ean,8)  = " + AspTip + "00000002" + AspTip + " AND SUBSTR(Ean,13,1)  = " + AspTip + "0" + AspTip + ")" + Chr(13)
    SQL = SQL + "            OR    (LPAD(Ean13,8)  = " + AspTip + "00000002" + AspTip + " AND SUBSTR(Ean13,13,1)  = " + AspTip + "0" + AspTip + ")" + Chr(13)
    SQL = SQL + "            GROUP BY  Setor" + Chr(13)
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " ORDER BY Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaSetor.AddItem (TblCons("Nome") + Space(40) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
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
Private Sub CmdSetorTodos_Click()
    For A = 0 To ListaSetor.ListCount - 1
        ListaSetorSelecionado.AddItem (ListaSetor.List(A))
    Next A
    ListaSetor.Clear
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub CmdSetorNenhum_Click()
    For A = 0 To ListaSetorSelecionado.ListCount - 1
        ListaSetor.AddItem (ListaSetorSelecionado.List(A))
    Next A
    ListaSetorSelecionado.Clear
    ListaSetor.SetFocus
End Sub
Private Sub ListaSetor_Click()
    LblDisp = Trim(ListaSetor)
End Sub
Private Sub ListaSetorSelecionado_Click()
    LblDisp = Trim(ListaSetorSelecionado)
End Sub
Private Sub CmdImpCancel_Click()
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdBalanca_Click()
    '****************************************************************************************************************************
    On Error GoTo 1000
    If ChkArquivo(0).Value = 1 Then
        Open TxtArqTexto + "CADTXT.TXT" For Input As #1
        While Not (EOF(1))
            Line Input #1, WW
            If Left(WW, 21) = "999999UFIM DE ARQUIVO" Then GoTo 100
        Wend
        GoTo 1000
    End If
100
    Close #1
    For A = 0 To 2
        If ArquivExiste(ArqPrg(A)) Then
            RetVal = Shell(ArqPrg(A), vbMaximizedFocus)
            Exit For
        End If
    Next A
    Close
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    End
    Unload Me
    Exit Sub
1000
    Close #1
    MsgBox "     ARQUIVO CORROMPIDO !!!" + Chr(13) + Chr(13) + "AGUARDE GERAÇÃO OBRIGATÓRIA", vbCritical, "Atenção ! ! !"
    CmdImpOK_Click
End Sub
Private Sub Exportar()
    Dim Arq As String
    FraPadrao.Visible = False
    Titulo = Me.Caption
    Msg = MsgBox("Deseja exportar o arquivos paras F:\VAREJO", vbQuestion + vbYesNo, "Atenção  ! ! !")
    If Msg = vbYes Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        Arq1 = "F:\VAREJO\NUTRI.TXT"
        Open Arq1 For Output As #1
        '************************************************************************************************************************
        Arq2 = "F:\VAREJO\REC_ASS.TXT"
        Open Arq2 For Output As #2
        '************************************************************************************************************************
        SQL = "SELECT * FROM CadProdutoReceita " + Chr(13)
        SQL = SQL + " WHERE NaoEnviar IS NULL" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("PORCAO"))) Then
                If Trim(TblCons("PORCAO")) <> "" Then
                    Me.Caption = Titulo + "      Gerando Produto : " + TblCons("Codigo")
                    MascTip = "######": MascCpo = Left(TblCons("Codigo"), 6): Mascara: Print #1, MascRet;
                    Print #1, Left(TblCons("Porcao") + Space(35), 35);
                    Print #1, MFormat(TblCons("VrCalorico"), "#####");
                    Print #1, MFormat(TblCons("VdCalorico"), "####");
                    Print #1, MFormat(TblCons("Carboidrato"), "#####");
                    Print #1, MFormat(TblCons("VdCarboidrato"), "####");
                    Print #1, MFormat(TblCons("Proteina"), "#####");
                    Print #1, MFormat(TblCons("VdProteina"), "####");
                    Print #1, MFormat(TblCons("Gordura") * 10, "#####");
                    Print #1, MFormat(TblCons("VdGordura"), "####");
                    Print #1, MFormat(TblCons("GorduraSaturada") * 10, "#####");
                    Print #1, MFormat(TblCons("VdGorduraSaturada"), "####");
                    Print #1, MFormat(TblCons("GorduraTrans") * 10, "#####");
                    Print #1, MFormat(TblCons("VdGorduraTrans"), "####");
                    '***************************** PRINT 1, MFORMAT(TBLCONS("COLESTEROL"), ""); *********************************
                    '***************************** PRINT 1, MFORMAT(TBLCONS("VDCOLESTEROL"), ""); *******************************
                    Print #1, MFormat(TblCons("FibraAlimentar"), "#####");
                    Print #1, MFormat(TblCons("VdFibraAlimentar"), "####");
                    Print #1, MFormat(TblCons("Calcio") * 10, "#####");
                    Print #1, MFormat(TblCons("VdCalcio"), "####");
                    Print #1, MFormat(Fix((CDbl(TblCons("Ferro")) * 10) + 0.5), "#####");
                    Print #1, MFormat(TblCons("VdFerro"), "####");
                    Print #1, MFormat(TblCons("Sodio"), "#####");
                    Print #1, MFormat(TblCons("VdSodio"), "####")
                End If
            End If
            If Len(Trim(TblCons("LINHA1"))) <> 0 Then
                '****************************************************************************************************************
                SQL = "SELECT Especie FROM CadProduto WHERE Codigo = " + AspTip + TblCons("CODIGO") + AspTip
                Set TblConsProd = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM CadProdutoEspecie WHERE Codigo = " + AspTip + TblConsProd("Especie") + AspTip
                Set TblConsProdEsp = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                Especie = Left(TblConsProdEsp("Nome") + Space(12), 12)
                If Left(Especie, 9) = "MERCEARIA" Then
                    Especie = Left("FRIOS" + Space(12), 12)
                End If
                Set TblConsProd = Nothing
                Set TblConsProdEsp = Nothing
                '****************************************************************************************************************
                Cpo = MChrDos(Especie, True)
                Print #2, Cpo;
                MascTip = "######": MascCpo = Left(TblCons("CODIGO"), 6): Mascara: Print #2, MascRet; MascRet;
                If Len(Trim(TblCons("LINHA1"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA1"), True): Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA2"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA2"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA3"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA3"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA4"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA4"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA5"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA5"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA6"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA6"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA7"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA7"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA8"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA8"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA9"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA9"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA10"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA10"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA11"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA11"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA12"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA12"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA13"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA13"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA14"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA14"), True): Print #2,: Print #2, Cpo + " ";
                If Len(Trim(TblCons("LINHA15"))) <> 0 Then Cpo = MChrDos(TblCons("LINHA15"), True): Print #2,: Print #2, Cpo + " ";
                Print #2, "@"
                '****************************************************************************************************************
            End If
            '  End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        Close #1
        Close #2
        Screen.MousePointer = vbHourglass
        Me.Caption = Titulo
        Screen.MousePointer = 0
        Msg = MsgBox("Arquivos exportados com Sucesso ..." + Chr(13) + Chr(13) + "Deseja visualizar o arquivo " + Arq + " ???", vbQuestion + vbYesNo, "Atenção  ! ! !")
        If Msg = vbYes Then
            If ArquivExiste("C:\Arquivos de programas\WindowsNT\Acessórios\Wordpad.exe") Then
                Editor = "C:\Arquivos de programas\WindowsNT\Acessórios\Wordpad.exe"
            End If
            If ArquivExiste("C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe") Then
                Editor = "C:\Arquivos de programas\Windows NT\Acessórios\Wordpad.exe"
            End If
            If ArquivExiste("C:\Program Files\Accessories\Wordpad.exe") Then
                Editor = "C:\Program Files\Accessories\Wordpad.exe"
            End If
            If ArquivExiste("C:\Arquivos de programas\Acessórios\Wordpad.exe") Then
                Editor = "C:\Arquivos de programas\Acessórios\Wordpad.exe"
            End If
            RetVal = Shell(Editor + " " + Arq1, vbMaximizedFocus)
            RetVal = Shell(Editor + " " + Arq2, vbMaximizedFocus)
            MsgBox ""
        End If
    End If
    FraPadrao.Visible = True
    Exit Sub
End Sub
Private Sub CmdSair_Click()
    FraRel.Visible = False
    OptRel(0).Value = True
End Sub
Private Sub CmdImp_Click()
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.WindowTitle = Me.Caption
    Imprimir.ReportFileName = CaminhoRelatorio + "SicBalanca.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    For A = 0 To ListaSetorSelecionado.ListCount - 1
        Setor = Right(ListaSetorSelecionado.List(A), 2)
        If Len(Trim(Setor)) > 0 Then
            If A = 0 Then
                Imprimir.SelectionFormula = "" + Chr(13)
                Imprimir.SelectionFormula = Imprimir.SelectionFormula + " {CadProduto.Setor} startswith [ "
            End If
            '********************************************************************************************************************
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + Chr(34) + Setor + Chr(34)
            '********************************************************************************************************************
            If A <> ListaSetorSelecionado.ListCount - 1 Then
                Imprimir.SelectionFormula = Imprimir.SelectionFormula + " ,"
            Else
                Imprimir.SelectionFormula = Imprimir.SelectionFormula + " ]"
            End If
        End If
    Next A
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblDisp.Caption = ""
    Exit Sub
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    SQL = "DELETE CargaPdvBalUso WHERE Usuario = " + MSqlStr(UsuarioOracle) + " AND Empresa = " + MSqlStr(EmpresaFixa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
