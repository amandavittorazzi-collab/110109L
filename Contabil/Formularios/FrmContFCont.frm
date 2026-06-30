VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContFCont 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerador do Sped FCont"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   225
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
   Icon            =   "FrmContFCont.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11245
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
         Left            =   8930
         TabIndex        =   57
         Top             =   5880
         Width           =   385
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   135
         Left            =   4080
         Top             =   5550
         Visible         =   0   'False
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   238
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
         FillColor       =   65280
         Picture         =   "FrmContFCont.frx":08CA
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.Frame Frame1 
         Caption         =   "DADOS DO CONTABILISTA/DIRETOR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   3915
         Left            =   3960
         TabIndex        =   11
         Top             =   1200
         Width           =   7455
         Begin VB.TextBox TxtQualificacaoDiretor 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   44
            Top             =   3420
            Width           =   3150
         End
         Begin VB.TextBox TxtQualificacaoCodDiretor 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6540
            MaxLength       =   3
            TabIndex        =   46
            Top             =   3420
            Width           =   780
         End
         Begin VB.TextBox TxtComplemento 
            Height          =   315
            Left            =   4450
            TabIndex        =   32
            Top             =   2010
            Width           =   2880
         End
         Begin VB.TextBox TxtCpfDiretor 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5670
            MaxLength       =   11
            TabIndex        =   36
            Top             =   2370
            Width           =   1680
         End
         Begin VB.TextBox TxtQualificacaoCod 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6540
            MaxLength       =   3
            TabIndex        =   42
            Top             =   3060
            Width           =   780
         End
         Begin VB.TextBox TxtQualificacao 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   40
            Top             =   3060
            Width           =   3150
         End
         Begin VB.TextBox TxtContabilista 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   13
            Top             =   255
            Width           =   6000
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   15
            Top             =   615
            Width           =   1680
         End
         Begin VB.TextBox TxtIeRg 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6000
            MaxLength       =   11
            TabIndex        =   17
            Top             =   615
            Width           =   1350
         End
         Begin VB.TextBox TxtCrc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   19
            Top             =   960
            Width           =   1450
         End
         Begin VB.TextBox TxtCep 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   8
            TabIndex        =   25
            Top             =   1305
            Width           =   1000
         End
         Begin VB.TextBox TxtEndereco 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   28
            Top             =   1665
            Width           =   5070
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6420
            MaxLength       =   5
            TabIndex        =   29
            Top             =   1665
            Width           =   880
         End
         Begin VB.TextBox TxtNomeDiretor 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   34
            Top             =   2355
            Width           =   3780
         End
         Begin VB.TextBox TxtBairro 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   31
            Top             =   2010
            Width           =   3120
         End
         Begin VB.TextBox TxtFone 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3660
            MaxLength       =   12
            TabIndex        =   21
            Top             =   960
            Width           =   1450
         End
         Begin VB.TextBox TxtFax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5880
            MaxLength       =   12
            TabIndex        =   23
            Top             =   990
            Width           =   1450
         End
         Begin VB.TextBox TxtEmail 
            Height          =   315
            Left            =   1350
            MaxLength       =   60
            TabIndex        =   38
            Top             =   2715
            Width           =   5985
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "&Qualifi Diretor :"
            Height          =   210
            Left            =   150
            TabIndex        =   43
            Top             =   3390
            Width           =   1065
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qualificação :"
            Height          =   210
            Left            =   4905
            TabIndex        =   45
            Top             =   3420
            Width           =   1320
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   5250
            TabIndex        =   35
            Top             =   2430
            Width           =   345
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qualificação :"
            Height          =   210
            Left            =   4905
            TabIndex        =   41
            Top             =   3060
            Width           =   1320
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Qualif.Contador:"
            Height          =   210
            Left            =   150
            TabIndex        =   39
            Top             =   3060
            Width           =   1170
         End
         Begin VB.Label LblContabilista 
            AutoSize        =   -1  'True
            Caption         =   "&Contabilista :"
            Height          =   210
            Left            =   150
            TabIndex        =   12
            Top             =   255
            Width           =   915
         End
         Begin VB.Label LblCnpjCpf 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   150
            TabIndex        =   14
            Top             =   630
            Width           =   345
         End
         Begin VB.Label LblIeRg 
            AutoSize        =   -1  'True
            Caption         =   "&Inscr.Est./Rg :"
            Height          =   210
            Left            =   4905
            TabIndex        =   16
            Top             =   615
            Width           =   1005
         End
         Begin VB.Label LblCrc 
            AutoSize        =   -1  'True
            Caption         =   "&Crc :"
            Height          =   210
            Left            =   150
            TabIndex        =   18
            Top             =   990
            Width           =   345
         End
         Begin VB.Label LblCep 
            AutoSize        =   -1  'True
            Caption         =   "&Cep :"
            Height          =   210
            Left            =   150
            TabIndex        =   24
            Top             =   1305
            Width           =   375
         End
         Begin VB.Label LblCepDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2355
            TabIndex        =   26
            Top             =   1305
            Width           =   4965
         End
         Begin VB.Label LblEndereco 
            AutoSize        =   -1  'True
            Caption         =   "&Endereço :"
            Height          =   210
            Left            =   150
            TabIndex        =   27
            Top             =   1665
            Width           =   780
         End
         Begin VB.Label LblDiretor 
            AutoSize        =   -1  'True
            Caption         =   "&Diretor :"
            Height          =   210
            Left            =   150
            TabIndex        =   33
            Top             =   2355
            Width           =   570
         End
         Begin VB.Label LblBairro 
            AutoSize        =   -1  'True
            Caption         =   "&Bairro :"
            Height          =   210
            Left            =   150
            TabIndex        =   30
            Top             =   2010
            Width           =   525
         End
         Begin VB.Label LblFone 
            AutoSize        =   -1  'True
            Caption         =   "&Fone :"
            Height          =   210
            Left            =   3090
            TabIndex        =   20
            Top             =   990
            Width           =   450
         End
         Begin VB.Label LblFax 
            AutoSize        =   -1  'True
            Caption         =   "&Fax :"
            Height          =   210
            Left            =   5220
            TabIndex        =   22
            Top             =   1050
            Width           =   360
         End
         Begin VB.Label LblEmail 
            AutoSize        =   -1  'True
            Caption         =   "&Email :"
            Height          =   210
            Left            =   150
            TabIndex        =   37
            Top             =   2715
            Width           =   450
         End
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   4100
         TabIndex        =   48
         Top             =   5850
         Width           =   4770
      End
      Begin VB.Frame Frame2 
         Height          =   5190
         Left            =   50
         TabIndex        =   1
         Top             =   180
         Width           =   3850
         Begin VB.TextBox TxtConta 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1860
            MaxLength       =   13
            TabIndex        =   7
            Top             =   4260
            Width           =   1680
         End
         Begin VB.Frame Frame3 
            Height          =   465
            Left            =   330
            TabIndex        =   52
            Top             =   3060
            Width           =   3165
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Trimestral"
               Height          =   225
               Index           =   1
               Left            =   1560
               TabIndex        =   54
               Top             =   150
               Width           =   1065
            End
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Anual"
               Height          =   225
               Index           =   0
               Left            =   360
               TabIndex        =   53
               Top             =   150
               Width           =   1065
            End
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2835
            MaxLength       =   4
            TabIndex        =   5
            Top             =   3765
            Width           =   720
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1755
            MaxLength       =   4
            TabIndex        =   3
            Top             =   3765
            Width           =   720
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "&Conta de Resultado :"
            Height          =   210
            Left            =   240
            TabIndex        =   6
            Top             =   4260
            Width           =   1500
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   30
            TabIndex        =   50
            Top             =   4770
            Width           =   3765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2595
            TabIndex        =   4
            Top             =   3780
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo (MMAA) :"
            Height          =   210
            Left            =   210
            TabIndex        =   2
            Top             =   3810
            Width           =   1275
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2565
            Left            =   90
            Picture         =   "FrmContFCont.frx":08E6
            Stretch         =   -1  'True
            Top             =   210
            Width           =   3615
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   5970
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
      Begin Threed.SSCommand CmdCancel 
         Height          =   600
         Left            =   9390
         TabIndex        =   49
         ToolTipText     =   "Sair"
         Top             =   5640
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContFCont.frx":1B50
      End
      Begin VBUProgressBarControl.VBUProgress XTermometro 
         Height          =   285
         Left            =   4050
         Top             =   5160
         Visible         =   0   'False
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   503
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
         FillColor       =   65280
         Picture         =   "FrmContFCont.frx":1E6A
         FillStyle       =   1
         Value           =   50
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   765
         Left            =   1980
         TabIndex        =   55
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5460
         Width           =   1845
         _Version        =   65536
         _ExtentX        =   3263
         _ExtentY        =   1349
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmContFCont.frx":1E86
      End
      Begin Threed.SSCommand CmdTeste 
         Height          =   765
         Left            =   90
         TabIndex        =   56
         ToolTipText     =   "Testar"
         Top             =   5460
         Width           =   1845
         _Version        =   65536
         _ExtentX        =   3263
         _ExtentY        =   1349
         _StockProps     =   78
         Caption         =   "&Testar"
         Outline         =   0   'False
         Picture         =   "FrmContFCont.frx":21A0
      End
      Begin VB.Label LblLinha 
         Alignment       =   2  'Center
         BackColor       =   &H0000FF00&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   10320
         TabIndex        =   51
         Top             =   5160
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.Label LblPeriodo 
         Alignment       =   2  'Center
         BackColor       =   &H00008000&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   345
         Left            =   7470
         TabIndex        =   9
         Top             =   240
         Width           =   3900
      End
      Begin VB.Label LblEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   735
         Left            =   3930
         TabIndex        =   8
         Top             =   240
         Width           =   3540
      End
      Begin VB.Label LblTipo 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMERCIO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   300
         Left            =   7500
         TabIndex        =   10
         Top             =   630
         Width           =   3900
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4100
         TabIndex        =   47
         Top             =   5640
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmContFCont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Linha
Dim LinhaAnalise
Dim Linha_Timer As Double
'********************************************************************************************************************************
Dim ArqOk As String
Dim ArqTmp As String
'********************************************************************************************************************************
Dim DataInicio As Date
Dim DataTermino As Date
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Dim R0000
Dim RI
Dim RI001
Dim RI050
Dim RI051
Dim RI075
Dim RI150
Dim RI155
Dim RI156
Dim RI200
Dim RI250
Dim RI350
Dim RI355
Dim RI990
Dim RJ
Dim RJ001
Dim RJ930
Dim RJ990
Dim RM
Dim RM001
Dim RM020
Dim RM030
Dim RM990
Dim T1
Dim T9
Dim R9999
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Dim WithEvents TblConsEmpresa As Recordset
Attribute TblConsEmpresa.VB_VarHelpID = -1
Dim WithEvents TblConsLivEmpresa As Recordset
Attribute TblConsLivEmpresa.VB_VarHelpID = -1
Dim WithEvents TblConsEmpresaCep As Recordset
Attribute TblConsEmpresaCep.VB_VarHelpID = -1
'********************************************************************************************************************************
Dim CodigoMunicipio As String
Dim CodigoMunicipioContador As String
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    XTermometro.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    LblTipo = TipoOracle
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Sped")) Then
        MkDir "F:\Sped"
    End If
    TxtArquivo = UCase("F:\SPED\FCONT" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("FCONT" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    LblEmpresa = TblWorkEmp("Empresa") + "-" + TblConsEmpresa("Nome") + vbCrLf + "CNPJ:" + TblConsEmpresa("Cnpj")
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    TxtDataInicio = "01" + Format(TblWorkEmp("Data"), "YY")
    TxtDataTermino = "12" + Format(TblWorkEmp("Data"), "YY")
    DataInicio = MDataPri(TxtDataInicio)
    DataTermino = MDataUlt(TxtDataTermino)
    '****************************************************************************************************************************
    LblPeriodo.Caption = TxtDataInicio + " A " + TxtDataTermino
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContContador = AbreTabela.SqlSELECT(SQL)
    If Not (TblContContador.EOF) Then
        If Not (IsNull(TblContContador("Contabilista"))) Then TxtContabilista = Trim(TblContContador("Contabilista")) Else TxtContabilista = ""
        If Not (IsNull(TblContContador("CnpjCpf"))) Then TxtCnpjCpf = Trim(TblContContador("CnpjCpf")) Else TxtCnpjCpf = ""
        If Not (IsNull(TblContContador("NomeDiretor"))) Then TxtNomeDiretor = Trim(TblContContador("NomeDiretor")) Else TxtNomeDiretor = ""
        If Not (IsNull(TblContContador("CpfDiretor"))) Then TxtCpfDiretor = Trim(TblContContador("CpfDiretor")) Else TxtCpfDiretor = ""
        If Not (IsNull(TblContContador("IeRg"))) Then TxtIeRg = Trim(TblContContador("IeRg")) Else TxtIeRg = ""
        If Not (IsNull(TblContContador("Crc"))) Then TxtCrc = Trim(TblContContador("Crc")) Else TxtCrc = ""
        If Not (IsNull(TblContContador("Cep"))) Then TxtCep = Trim(TblContContador("Cep")) Else TxtCep = ""
        If Not (IsNull(TblContContador("Endereco"))) Then TxtEndereco = Trim(TblContContador("Endereco")) Else TxtEndereco = ""
        If Not (IsNull(TblContContador("Numero"))) Then TxtNumero = Trim(TblContContador("Numero")) Else TxtNumero = ""
        If Not (IsNull(TblContContador("Complemento"))) Then TxtComplemento = Trim(TblContContador("Complemento")) Else TxtComplemento = ""
        If Not (IsNull(TblContContador("Bairro"))) Then TxtBairro = Trim(TblContContador("Bairro")) Else TxtBairro = ""
        If Not (IsNull(TblContContador("Fone"))) Then TxtFone = Trim(TblContContador("Fone")) Else TxtFone = ""
        If Not (IsNull(TblContContador("Fax"))) Then TxtFax = Trim(TblContContador("Fax")) Else TxtFax = ""
        If Not (IsNull(TblContContador("Email"))) Then TxtEmail = Trim(TblContContador("Email")) Else TxtEmail = ""
        If Not (IsNull(TblContContador("Qualificacao"))) Then TxtQualificacao = Trim(TblContContador("Qualificacao")) Else TxtQualificacao = ""
        If Not (IsNull(TblContContador("QualificacaoCod"))) Then TxtQualificacaoCod = Trim(TblContContador("QualificacaoCod")) Else TxtQualificacaoCod = ""
        If Not (IsNull(TblContContador("FuncaoDiretor"))) Then TxtQualificacaoDiretor = Trim(TblContContador("FuncaoDiretor")) Else TxtQualificacaoDiretor = ""
        If Not (IsNull(TblContContador("QualifCodDiretor"))) Then TxtQualificacaoCodDiretor = Trim(TblContContador("QualifCodDiretor")) Else TxtQualificacaoCodDiretor = ""
        If Not (IsNull(TblContContador("Resultado"))) Then TxtConta = Trim(TblContContador("Resultado")) Else TxtConta = ""
    End If
    DescricaoCep
    OptPeriodo(0).Value = True
End Sub
Private Sub GravarContador()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    SQL = "SELECT CrcUf," + Chr(13)
    SQL = SQL + " CrcValidade," + Chr(13)
    SQL = SQL + " Sequencial" + Chr(13)
    SQL = SQL + " FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Contabilista": CpoTxt(NCpo) = TxtContabilista: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpf": CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "NomeDiretor": CpoTxt(NCpo) = TxtNomeDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CpfDiretor": CpoTxt(NCpo) = TxtCpfDiretor: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "IeRg": CpoTxt(NCpo) = TxtIeRg: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Crc": CpoTxt(NCpo) = TxtCrc: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = TxtComplemento: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Bairro": CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fone": CpoTxt(NCpo) = TxtFone: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fax": CpoTxt(NCpo) = TxtFax: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Email": CpoTxt(NCpo) = TxtEmail: CpoMas(NCpo) = "A60"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualificacao": CpoTxt(NCpo) = TxtQualificacao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCod": CpoTxt(NCpo) = TxtQualificacaoCod: CpoMas(NCpo) = "A3"
    'NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoDiretor": CpoTxt(NCpo) = TxtQualificacaoDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "FuncaoDiretor": CpoTxt(NCpo) = TxtQualificacaoDiretor: CpoMas(NCpo) = "A50"
    'NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCodDiretor": CpoTxt(NCpo) = TxtQualificacaoCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualifCodDiretor": CpoTxt(NCpo) = TxtQualificacaoCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Resultado": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcUf": CpoTxt(NCpo) = MNull(TblConsContador("CrcUf")): CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcValidade": CpoTxt(NCpo) = MNull(TblConsContador("CrcValidade")): CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sequencial": CpoTxt(NCpo) = MNull(TblConsContador("Sequencial")): CpoMas(NCpo) = "A50"
   '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "UPDATE ContContador SET " + Chr(13)
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                CpoDad = MSqlStr(MascRet)
            End If
            If Left(CpoMas(A), 1) = "A" Then
                CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                CpoDad = MSqlStr(Trim(CpoTxt(A)))
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                CpoDad = MascRetSql
            End If
            If A <> NCpo Then
                SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
            Else
                SQL = SQL + Cpo(A) + " = " + CpoDad
            End If
        Else
            If A <> NCpo Then
                SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
            Else
                SQL = SQL + Cpo(A) + " = NULL"
            End If
        End If
    Next A
    SQL = SQL + Chr(13) + "WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Private Sub TxtContabilista_GotFocus()
    TxtContabilista.SelStart = 0
    TxtContabilista.SelLength = Len(TxtContabilista)
    TxtContabilista.BackColor = &H80000016
End Sub
Private Sub TxtContabilista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilista_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilista_LostFocus()
    TxtContabilista.BackColor = &H80000005
End Sub
Private Sub TxtNomeDiretor_GotFocus()
    TxtNomeDiretor.SelStart = 0
    TxtNomeDiretor.SelLength = Len(TxtNomeDiretor)
    TxtNomeDiretor.BackColor = &H80000016
End Sub
Private Sub TxtNomeDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeDiretor_LostFocus()
    TxtNomeDiretor.BackColor = &H80000005
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCnpjCpf.BackColor = &H80000005
    If Len(TxtCnpjCpf) <> 0 Then
        TxtCnpjCpf = PFormat(TxtCnpjCpf, "{###########}")
    End If
End Sub
Private Sub TxtCpfDiretor_GotFocus()
    TxtCpfDiretor.SelStart = 0
    TxtCpfDiretor.SelLength = Len(TxtCpfDiretor)
    TxtCpfDiretor.BackColor = &H80000016
End Sub
Private Sub TxtCpfDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCpfDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCpfDiretor_LostFocus()
    TxtCpfDiretor.BackColor = &H80000005
    If Len(TxtCpfDiretor) <> 0 Then
        TxtCpfDiretor = PFormat(TxtCpfDiretor, "{###########}")
    End If
End Sub

Private Sub TxtIeRg_GotFocus()
    TxtIeRg.SelStart = 0
    TxtIeRg.SelLength = Len(TxtIeRg)
    TxtIeRg.BackColor = &H80000016
End Sub
Private Sub TxtIeRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIeRg_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIeRg_LostFocus()
    TxtIeRg.BackColor = &H80000005
End Sub
Private Sub TxtCrc_GotFocus()
    TxtCrc.SelStart = 0
    TxtCrc.SelLength = Len(TxtCrc)
    TxtCrc.BackColor = &H80000016
End Sub
Private Sub TxtCrc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrc_LostFocus()
    TxtCrc.BackColor = &H80000005
End Sub
Private Sub TxtDataInicio_GotFocus()
    If TxtEmpresa <> "" And (TxtDataInicio = "" Or Val(TxtDataInicio) = 0) Then
        TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
    End If
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataInicio_LostFocus()
    TxtDataInicio.BackColor = &H80000005
    If Len(TxtDataInicio) <> 0 Then
        Set Foco = Me.TxtDataInicio
        TxtDataInicio = MFormat(TxtDataInicio, "####")
        DataInicio = MDataPri(TxtDataInicio)
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
    End If
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataTermino_LostFocus()
    TxtDataTermino.BackColor = &H80000005
    If Len(TxtDataTermino) <> 0 Then
        Set Foco = Me.TxtDataTermino
        TxtDataTermino = MFormat(TxtDataTermino, "####")
        DataTermino = MDataUlt(TxtDataTermino)
    End If
End Sub
Private Sub TxtConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        FocoPoint = True
        Set Foco = Me.TxtConta
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtConta_LostFocus()
    MensStatusBar ""
    If Len(TxtConta) <> 0 Then
        If Len(TxtConta) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtConta, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtConta = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtConta: Mascara: TxtConta = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtConta) < 999999 Then
           TxtConta = Left(CStr(MVal(TxtConta)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtConta.BackColor = &H80000005
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        TxtCep = PFormat(TxtCep, "########")
        DescricaoCep
    End If
End Sub
Private Sub DescricaoCep()
    If TxtCep = "" Then Exit Sub
    On Error Resume Next
    CepPadrao = TxtCep: VerCepPadrao
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If TxtCep <> "" Then
            MsgBox "Cep Não Cadastrado", vbExclamation, "Atenção"
            TxtCep = ""
            TxtCep.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNumero = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtNumero
        FrmGridNumero.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEmail.SelStart = 0
    TxtEmail.SelLength = Len(TxtEmail)
    TxtEmail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEmail.BackColor = &H80000005
End Sub
Private Sub TxtQualificacao_GotFocus()
    TxtQualificacao.SelStart = 0
    TxtQualificacao.SelLength = Len(TxtQualificacao)
    TxtQualificacao.BackColor = &H80000016
End Sub
Private Sub TxtQualificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacao_LostFocus()
    TxtQualificacao.BackColor = &H80000005
End Sub
Private Sub TxtQualificacaocod_GotFocus()
    TxtQualificacaoCod.SelStart = 0
    TxtQualificacaoCod.SelLength = Len(TxtQualificacaoCod)
    TxtQualificacaoCod.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaocod_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaocod_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaocod_LostFocus()
    TxtQualificacaoCod.BackColor = &H80000005
End Sub
Private Sub TxtQualificacaoDiretor_GotFocus()
    TxtQualificacaoDiretor.SelStart = 0
    TxtQualificacaoDiretor.SelLength = Len(TxtQualificacaoDiretor)
    TxtQualificacaoDiretor.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaoDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaoDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaoDiretor_LostFocus()
    TxtQualificacaoDiretor.BackColor = &H80000005
End Sub
Private Sub TxtQualificacaoCodDiretor_GotFocus()
    TxtQualificacaoCodDiretor.SelStart = 0
    TxtQualificacaoCodDiretor.SelLength = Len(TxtQualificacaoCodDiretor)
    TxtQualificacaoCodDiretor.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaoCodDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaoCodDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaoCodDiretor_LostFocus()
    TxtQualificacaoCodDiretor.BackColor = &H80000005
End Sub
Private Sub CmdImpOK_Click()
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtConta = "" Then
        MsgBox "Conta Resultado Não Cadastrada", vbExclamation, "Atenção"
        TxtConta.SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    GravarContador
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
    SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
    Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
    CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
    Set TblConsEmpresaMun = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
    Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
    CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
    Set TblConsContadorMun = Nothing
    '****************************************************************************************************************************
    ArqOk = TxtArquivo
    ArqTmp = Replace(UCase(TxtArquivo), "TXT", "TMP")
    Open ArqTmp For Output As #1
    '****************************************************************************************************************************
    Linha = 0
    LinhaAnalise = 0
    '****************************************************************************************************************************
    '********************************************* TOTALIZADOR ******************************************************************
    '****************************************************************************************************************************
    R0 = 1
    R0000 = 0
    RI001 = 0
    RI = 0
    RI050 = 0
    RI051 = 0
    RI075 = 0
    RI150 = 0
    RI155 = 0
    RI156 = 0
    RI200 = 0
    RI250 = 0
    RI350 = 0
    RI355 = 0
    RI990 = 0
    RJ = 1
    RJ001 = 0
    RJ930 = 0
    RJ990 = 0
    RM = 1
    RM001 = 0
    RM020 = 0
    RM030 = 0
    RM990 = 0
    T1 = 1
    T9 = 1
    R9999 = 1
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 180
    
    '****************************************************************************************************************************
    XTermometro.Visible = True: LblLinha.Visible = True
    '****************************************************************************************************************************
    Registro_0000
    Registro_I001
    Registro_I050    'I051 O052 FILHO
    Registro_I075
    Registro_I150    'I155/I156 É FILHO
   'Registro_I200    'I250 É FILHO  (NÃO ENVIAR)
    Registro_I350    'I355 É FILHO
    Registro_I990
    Registro_J001
    Registro_J930
    Registro_J990
    Registro_M001
    Registro_M020
    Registro_M030
    Registro_M990
    '****************************************************************************************************************************
    Registro_9001
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(ArqTmp)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = "Processando : GERAÇÃO TXT"
    LblMns.Caption = "GERAÇÃO :  Arquivo Texto": DoEvents
    '****************************************************************************************************************************
    Open ArqTmp For Input As #1
    Open ArqOk For Output As #2
    While Not (EOF(1))
        Line Input #1, WW
        Print #2, Replace(WW, "@@@@@", Trim(CStr(R9999)))
        Termometro.Value = Termometro.Value + Len(WW) + 2: DoEvents
    Wend
    Close
    Kill ArqTmp
    '****************************************************************************************************************************
    CmdImpOk.Enabled = True
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Visible = False: LblLinha.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    LblMns.Caption = ""
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
End Sub
Private Sub Registro_0000()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0000 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0000 "
    LblMns.Caption = "REGISTRO 0000": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0000"; "|";                                                                                                       '01-TIPO
    Print #1, "LALU"; "|";                                                                                                       '02-TEXTO FIXO CONTENDO "LALU".
    Print #1, Replace(DataInicio, "/", ""); "|";                                                                                 '03-INICIO
    Print #1, Replace(DataTermino, "/", ""); "|";                                                                                '04-TERMINO
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '05-NOME
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '06-CNPJCPF
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '07-UF
    Print #1, TblConsEmpresa("IE"); "|";                                                                                         '08-IE
    Print #1, CodigoMunicipio; "|";                                                                                              '09-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '10-I.MUNICIPAL
    Print #1, "|";                                                                                                               '11-INDICADOR DE SITUAÇÃO ESPECIAL
    Print #1, "3|"                                                                                                               '12-INDICADOR DE INÍCIO DE PERÍODO 0-Início no primeiro dia do ano
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0000 = R0000 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 5
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I001 "
    LblMns.Caption = "REGISTRO I001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I001"; "|";                                                                                                       'TIPO
    Print #1, "0"; "|"                                                                                                           'DADOS INFORMATDOS 0 SIM/1 NÃO
    '****************************************************************************************************************************
    R0 = R0 + 1
    RI001 = RI001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 5
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I050()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I050 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I050"
    LblMns.Caption = "REGISTRO I050 - Contas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Sped," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Conta," + Chr(13)
    SQL = SQL + " Elementar" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_I050 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I050.EOF) Then
        TblCons_I050.MoveFirst
        While Not (TblCons_I050.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            CtaOk = True
            If Trim(MNull(TblCons_I050("Sped"))) = "" Then CtaOk = False
            SQL = " SELECT ABS(SaldoInicial) + Debito + Credito AS Total" + Chr(13)
            SQL = SQL + " FROM  ContPlanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Total = TblCons("Total")
            Set TblCons = Nothing
            If TblCons_I050("Elementar") = "B" Then CtaOk = True
            If Total <> 0 Then CtaOk = True
            If CtaOk = False Then GoTo 1000
            Natureza = MNull(TblCons_I050("Conta"))
            Set TblCons = Nothing
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "I050"; "|";                                                                                               '01-TIPO
            Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                       '02-DATA INCLUSÃO
            Print #1, MNull(Natureza); "|";                                                                                      '03-CODIGO DA NATUREZA
            If TblCons_I050("Elementar") = "E" Then
               Print #1, "A"; "|";                                                                                               '04-SINTETICA/ANALITICA
            Else
               Print #1, "S"; "|";
            End If
            If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '05-Nivel
            If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_I050("Classificacao")) = 1 Then Print #1, "1"; "|";
            Print #1, TblCons_I050("Classificacao"); "|";                                                                        '06-CONTA ANALITICA
            If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, Left(TblCons_I050("Grupo"), 6); "|";                       '07-GRUPO
            If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, Left(TblCons_I050("Grupo"), 4); "|";
            If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, Left(TblCons_I050("Grupo"), 2); "|";
            If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, Left(TblCons_I050("Grupo"), 1); "|";
            If Len(TblCons_I050("Classificacao")) = 1 Then Print #1, "|";
            Print #1, TblCons_I050("Descricao"); "|"                                                                             '08-DESCRICAO
            RI = RI + 1
            RI050 = RI050 + 1
            R9999 = R9999 + 1
            AnalisaLinha
           '****************************************************************************************************************************
           '********************************************* REGISTRO I051 ****************************************************************
           '****************************************************************************************************************************
            If TblCons_I050("Elementar") = "E" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Descricao" + Chr(13)
                SQL = SQL + " FROM ContSpedPlano" + Chr(13)
                SQL = SQL + " WHERE Classificacao =" + MSqlStr(TblCons_I050("Sped")) + Chr(13)
                Set TblCons_I051 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons_I051.EOF) Then
                    Print #1, "|";
                    Print #1, "I051"; "|";                                                                                       '01-TIPO
                    Print #1, "10"; "|";                                                                                         '02-CODIGO DA INSTITUIÇÃO
                    Print #1, "|";                                                                                               '03-CCUSTO
                    ClasSped = MOcor_Busca(TblCons_I051("Classificacao"), 1, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 2, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 3, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 4, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 5, ".")
                    If Len(TblCons_I051("Classificacao")) > 13 Then
                        If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 6, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 7, ".")
                    End If
                    Print #1, ClasSped; "|"                                                                                      '04-CONTA REFERENCIAL
                    Me.Caption = "Processando : REGISTRO I050      CONTA : " + ClasSped + "/" + TblCons_I050("Classificacao")
                    RI = RI + 1
                    RI051 = RI051 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '****************************************************************************************************************************
                End If
                Set TblCons_I051 = Nothing
                 '****************************************************************************************************************************
'                '********************************************* REGISTRO I052 ****************************************************************
'                '****************************************************************************************************************************
'                Print #1, "|";
'                Print #1, "I052"; "|";                                                                                           '01-TIPO
'                Print #1, "|";                                                                                                   '02-CCUSTO CONCENTRADOR
'                If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, Left(TblCons_I050("Grupo"), 6); "|"                    '03-AGLUTINADOR DE BALANÇO
'                If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, Left(TblCons_I050("Grupo"), 4); "|"
'                If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, Left(TblCons_I050("Grupo"), 2); "|"
'                If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, Left(TblCons_I050("Grupo"), 1); "|"
'                If Len(TblCons_I050("Classificacao")) = 1 Then Print #1,   "|";
'                RI = RI + 1
'                RI052 = RI052 + 1
'                R9999 = R9999 + 1
'                AnalisaLinha
            End If
            '****************************************************************************************************************************
1000
            TblCons_I050.MoveNext
        Wend
    End If
    Set TblCons_I050 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I075()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I075 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I075"
    LblMns.Caption = "REGISTRO I075 - Historicos": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,DECODE(Codigo,'000','LCTO.',Nome) AS Nome FROM CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT NVL(TipoMovimento,'000') FROM ContLancamento" + Chr(13)
    SQL = SQL + "                  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND   Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_I075 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I075.EOF) Then
        TblCons_I075.MoveFirst
        While Not (TblCons_I075.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "I075"; "|";                                                                                               '01-TIPO
            Print #1, TblCons_I075("Codigo"); "|";                                                                               '02-CODIGO
            Print #1, TblCons_I075("Nome"); "|"                                                                                  '03-DESCRICAO
            RI = RI + 1
            RI075 = RI075 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons_I075.MoveNext
        Wend
    End If
    Set TblCons_I075 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 10
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I150 ****************************************************************
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        Me.Caption = "Processando : REGISTRO I150 "
        LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + TxtDataInicio: DoEvents
        '****************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp AS" + Chr(13)
        SQL = SQL + " SELECT * FROM ContPlanoSaldo" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataInicio) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSdoFinalTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_ContPlanoSdoFinalTmp AS" + Chr(13)
        SQL = SQL + " SELECT * FROM ContPlanoSaldo" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   Classificacao NOT IN (SELECT Classificacao FROM  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoFinalTmp SET" + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(TxtDataInicio) + "," + Chr(13)
        SQL = SQL + " SaldoInicial = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Debito = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " Credito = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " SaldoFinal = " + MSqlNum(0) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp" + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_ContPlanoSdoFinalTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_001 ON ContPlanoSdoTmp (Credito) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_002 ON ContPlanoSdoTmp (Debito)  COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_003 ON ContPlanoSdoTmp (Empresa) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_004 ON ContPlanoSdoTmp (Final)   COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_005 ON ContPlanoSdoTmp (Inicial) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_006 ON ContPlanoSdoTmp (MesAno)  COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_007 ON ContPlanoSdoTmp (Redutor) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = 12
        Termometro.Visible = True
        '************************************************************************************************************************
        MesBase = TxtDataInicio
        While (MesBase <> TxtDataTermino)
            MesBase = MDataPrx(MesBase)
            '************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO I150 "
            LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + MesBase: DoEvents
            '************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
            SQL = SQL + " T.Debito = T.Debito + NVL((SELECT Debito FROM  ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                            WHERE T.Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                            AND   T.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                            AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            SQL = SQL + "                            ,0)" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE T.Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   T.Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
            SQL = SQL + " T.Credito = T.Credito + NVL((SELECT Credito FROM  ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                              WHERE T.Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                              AND   T.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                              AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                             )" + Chr(13)
            SQL = SQL + "                            ,0)" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE T.Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   T.Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
            SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0)"
            AbreTabela.SqlSELECT (SQL)
        Wend
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I150 "
        LblMns.Caption = "REGISTRO I150 - Saldos Anual": DoEvents
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "I150"; "|";                                                                                                       '01-TIPO
        Print #1, Format(MDataPri(TxtDataInicio), "DDMMYYYY"); "|";                                                                  '02-DATA INICIO
        Print #1, Format(MDataUlt(TxtDataTermino), "DDMMYYYY"); "|"                                                                  '03-DATA TERMINO
        RI = RI + 1
        RI150 = RI150 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '************************************************************************************************************************
        '***************************************** REGISTRO I155 ****************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I155"
        LblMns.Caption = "REGISTRO I155 - Saldos Anual": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Redutor<>'00000-0'" + Chr(13)
        SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
        SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) <> 0" + Chr(13)
        SQL = SQL + " AND   Classificacao IN (SELECT Classificacao FROM ContPlano WHERE Conta IN ('01','02','03') AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao" + Chr(13)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons_I155 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons_I155.EOF) Then
            TblCons_I155.MoveFirst
            While Not (TblCons_I155.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                Print #1, "|";
                Print #1, "I155"; "|";                                                                                               '01-TIPO
                Print #1, TblCons_I155("Classificacao"); "|";                                                                        '02-CLASSIFICACAO
                Print #1, "|";                                                                                                       '03-CCUSTO
                Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoInicial")), "9999999999#,##")); "|";                                   '04-SALDOINICIAL
                Print #1, MDC(TblCons_I155("SaldoInicial")); "|";                                                                    '05-SALDOINICIAL D/C
                Print #1, Trim(PFormat(TblCons_I155("Debito"), "9999999999#,##")); "|";                                              '06-DEBITO
                Print #1, Trim(PFormat(TblCons_I155("Credito"), "9999999999#,##")); "|";                                             '07-CREDITO
                Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoFinal")), "9999999999#,##")); "|";                                     '08-SALDOFINAL
                Print #1, MDC(TblCons_I155("SaldoFinal")); "|"                                                                       '09-SALDOFINAL D/C
                RI = RI + 1
                RI155 = RI155 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '************************************************************************************************************************
                '***************************************** REGISTRO I156 ****************************************************************
                '************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO I156"
                LblMns.Caption = "REGISTRO I156 - Saldos Anual": DoEvents
                '************************************************************************************************************************
                SQL = " SELECT Sped FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons_I155("Classificacao")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                Set TblCons_I156 = AbreTabela.SqlSELECT(SQL)
                '************************************************************************************************************************
                Print #1, "|";
                Print #1, "I156"; "|";                                                                                               '01-TIPO
                Print #1, TblCons_I156("Sped"); "|";                                                                                 '02-REFERENCIAL
                Print #1, Trim(PFormat(TblCons_I155("Debito"), "9999999999#,##")); "|";                                              '03-DEBITO
                Print #1, Trim(PFormat(TblCons_I155("Credito"), "9999999999#,##")); "|"                                              '04-CREDITO
                RI = RI + 1
                RI156 = RI156 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '************************************************************************************************************************
                Set TblCons_I156 = Nothing
                '************************************************************************************************************************
                TblCons_I155.MoveNext
            Wend
        End If
        Set TblCons_I155 = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        XTermometro.Value = XTermometro.Value + 30
        
        '****************************************************************************************************************************
    End If
    If OptPeriodo(1).Value = True Then
        For Trimestre = 1 To 4
            If Trimestre = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
            If Trimestre = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
            If Trimestre = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
            If Trimestre = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
            '****************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO I150 "
            LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + DtInicio: DoEvents
            '****************************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp AS" + Chr(13)
            SQL = SQL + " SELECT * FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(DtInicio) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_001 ON ContPlanoSdoTmp (Credito) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_002 ON ContPlanoSdoTmp (Debito)  COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_003 ON ContPlanoSdoTmp (Empresa) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_004 ON ContPlanoSdoTmp (Final)   COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_005 ON ContPlanoSdoTmp (Inicial) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_006 ON ContPlanoSdoTmp (MesAno)  COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "CREATE INDEX Ix_ContPlanoSdoTmp_007 ON ContPlanoSdoTmp (Redutor) COMPUTE STATISTICS NOLOGGING TABLESPACE Indices"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Termometro.Value = 0
            Termometro.Min = 0
            Termometro.Max = 12
            Termometro.Visible = True
            '************************************************************************************************************************
            MesBase = DtInicio
            While (MesBase <> DtTermino)
                MesBase = MDataPrx(MesBase)
                '************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO I150 "
                LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + MesBase: DoEvents
                '************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '************************************************************************************************************************
                SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
                SQL = SQL + " T.Debito = T.Debito +   (SELECT Debito FROM  ContPlanoSaldo S" + Chr(13)
                SQL = SQL + "                          WHERE T.Redutor = S.Redutor" + Chr(13)
                SQL = SQL + "                          AND   T.Empresa = S.Empresa" + Chr(13)
                SQL = SQL + "                          AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + "                         )" + Chr(13)
                SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
                SQL = SQL + "                          WHERE T.Redutor = X.Redutor" + Chr(13)
                SQL = SQL + "                          AND   T.Empresa = X.Empresa" + Chr(13)
                SQL = SQL + "                         )"
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
                SQL = SQL + " T.Credito = T.Credito + (SELECT Credito FROM  ContPlanoSaldo S" + Chr(13)
                SQL = SQL + "                          WHERE T.Redutor = S.Redutor" + Chr(13)
                SQL = SQL + "                          AND   T.Empresa = S.Empresa" + Chr(13)
                SQL = SQL + "                          AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + "                         )" + Chr(13)
                SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
                SQL = SQL + "                          WHERE T.Redutor = X.Redutor" + Chr(13)
                SQL = SQL + "                          AND   T.Empresa = X.Empresa" + Chr(13)
                SQL = SQL + "                         )"
                AbreTabela.SqlSELECT (SQL)
                '************************************************************************************************************************
                SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
                SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0)"
                AbreTabela.SqlSELECT (SQL)
            Wend
            '************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO I150 "
            LblMns.Caption = "REGISTRO I150 - Saldos Anual": DoEvents
            '************************************************************************************************************************
            Print #1, "|";
            Print #1, "I150"; "|";                                                                                                       '01-TIPO
            Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-DATA INICIO
            Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|"                                                                       '03-DATA TERMINO
            RI = RI + 1
            RI150 = RI150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '************************************************************************************************************************
            '***************************************** REGISTRO I155 ****************************************************************
            '************************************************************************************************************************
            
            Me.Caption = "Processando : REGISTRO I155"
            LblMns.Caption = "REGISTRO I155 - Saldos Trimestral": DoEvents
            '************************************************************************************************************************
            SQL = " SELECT DISTINCT S.* FROM " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp S," + Chr(13)
            SQL = SQL + " ContPlanoSaldo P" + Chr(13)
            SQL = SQL + " WHERE S.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   S.Redutor<>'00000-0'" + Chr(13)
            SQL = SQL + " AND   S.Elementar = 'E'" + Chr(13)
            SQL = SQL + " AND   S.Classificacao IN (SELECT Classificacao FROM ContPlano WHERE Conta IN ('01','02','03') AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
            SQL = SQL + " AND   S.Classificacao = P.Classificacao" + Chr(13)
            SQL = SQL + " AND   S.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   SUBSTR(P.MesAno,3,2) = " + MSqlStr(Right(TxtDataTermino, 2)) + Chr(13)
            SQL = SQL + " AND   Abs(P.SaldoInicial) + P.Debito + P.Credito + Abs(P.SaldoFinal) <> 0" + Chr(13)
            SQL = SQL + " ORDER BY S.Classificacao"
            
            Termometro.Value = 0
            Termometro.Min = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '************************************************************************************************************************
            Set TblCons_I155 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I155.EOF) Then
                TblCons_I155.MoveFirst
                While Not (TblCons_I155.EOF)
                    '****************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Print #1, "|";
                    Print #1, "I155"; "|";                                                                                               '01-TIPO
                    Print #1, TblCons_I155("Classificacao"); "|";                                                                        '02-CLASSIFICACAO
                    Print #1, "|";                                                                                                       '03-CCUSTO
                    Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoInicial")), "9999999999#,##")); "|";                                   '04-SALDOINICIAL
                    Print #1, MDC(TblCons_I155("SaldoInicial")); "|";                                                                    '05-SALDOINICIAL D/C
                    Print #1, Trim(PFormat(TblCons_I155("Debito"), "9999999999#,##")); "|";                                              '06-DEBITO
                    Print #1, Trim(PFormat(TblCons_I155("Credito"), "9999999999#,##")); "|";                                             '07-CREDITO
                    Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoFinal")), "9999999999#,##")); "|";                                     '08-SALDOFINAL
                    Print #1, MDC(TblCons_I155("SaldoFinal")); "|"                                                                       '09-SALDOFINAL D/C
                    RI = RI + 1
                    RI155 = RI155 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************************
                    '***************************************** REGISTRO I156 ****************************************************************
                    '************************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO I156"
                    LblMns.Caption = "REGISTRO I156 - Saldos Anual": DoEvents
                    '************************************************************************************************************************
                    SQL = " SELECT Sped FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons_I155("Classificacao")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                    Set TblCons_I156 = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************************
                    Print #1, "|";
                    Print #1, "I156"; "|";                                                                                               '01-TIPO
                    Print #1, TblCons_I156("Sped"); "|";                                                                                 '02-REFERENCIAL
                    Print #1, Trim(PFormat(TblCons_I155("Debito"), "9999999999#,##")); "|";                                              '03-DEBITO
                    Print #1, Trim(PFormat(TblCons_I155("Credito"), "9999999999#,##")); "|"                                              '04-CREDITO
                    RI = RI + 1
                    RI156 = RI156 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************************
                    Set TblCons_I156 = Nothing
                    '************************************************************************************************************************
                    TblCons_I155.MoveNext
                Wend
            End If
            Set TblCons_I155 = Nothing
            '************************************************************************************************************************
        Next Trimestre
        '************************************************************************************************************************
        Termometro.Visible = False
        XTermometro.Value = XTermometro.Value + 30
        
        '****************************************************************************************************************************
    End If
End Sub
Private Sub Registro_I200()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I200"
    LblMns.Caption = "REGISTRO I200 - Lancamentos": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Data,MAX(Registro) AS Registro,Lote,SUM(Decode(DEBITE,'00000-0',Valor/2,Decode(CREDITE,'00000-0',Valor/2,Valor)))  AS Valor FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " GROUP BY Data,Lote" + Chr(13)
    SQL = SQL + " ORDER BY Data,Registro,Lote"
    Set TblCons_I200 = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    If Not (TblCons_I200.EOF) Then
        TblCons_I200.MoveFirst
        While Not (TblCons_I200.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "I200"; "|";                                                                                               '01-TIPO
            Print #1, TblCons_I200("Registro") + TblCons_I200("Lote"); "|";                                                      '02-REGISTRO
            Print #1, Format(TblCons_I200("Data"), "DDMMYYYY"); "|";                                                             '03-DATA
            Print #1, Trim(PFormat(TblCons_I200("Valor"), "9999999999#,##")); "|";                                               '04-VALOR
            If TblCons_I200("Lote") <> "999999" Then
                Print #1, "N"; "|"                                                                                               '05-TIPO (NORMAL/ENCERRAMENTO)
            Else
                Print #1, "E"; "|"
            End If
            RI = RI + 1
            RI200 = RI200 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            '************************************* REGISTRO I250 ****************************************************************
            '********************************************************************************************************************
            SQL = " SELECT L.Registro AS Registro," + Chr(13)
            SQL = SQL + " L.Lote AS Lote," + Chr(13)
            SQL = SQL + " L.Valor AS Valor," + Chr(13)
            SQL = SQL + " NVL(PD.Classificacao,'00000000000-0') AS Debite," + Chr(13)
            SQL = SQL + " NVL(PC.Classificacao,'00000000000-0') AS Credite," + Chr(13)
            SQL = SQL + " NVL(L.TipoMovimento,'000') AS CodHistorico," + Chr(13)
            SQL = SQL + " L.Historico AS Historico" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L,ContPlano PD,ContPlano PC" + Chr(13)
            SQL = SQL + " WHERE PD.Empresa = L.Empresa" + Chr(13)
            SQL = SQL + " AND   PC.Empresa = L.Empresa" + Chr(13)
            SQL = SQL + " AND   PD.Redutor = L.Debite" + Chr(13)
            SQL = SQL + " AND   PC.Redutor = L.Credite" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr(TblCons_I200("Lote")) + Chr(13)
            SQL = SQL + " AND   L.Data  = " + MSqlDat(TblCons_I200("Data"))
            '********************************************************************************************************************
            DocsOk = False
            Set TblCons_I250 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I250.EOF) Then
                TblCons_I250.MoveFirst
                While Not (TblCons_I250.EOF)
                    If TblCons_I250("Debite") <> "00000000000-0" Then
                        Print #1, "|";
                        Print #1, "I250"; "|";                                                                                      '01-TIPO
                        Print #1, TblCons_I250("Debite"); "|";                                                                      '02-CLASSIFICACAO
                        Print #1, "|";                                                                                              '03-CCUSTO
                        Print #1, Trim(PFormat(TblCons_I250("Valor"), "9999999999#,##")); "|";                                      '04-VALOR
                        Print #1, "D"; "|";                                                                                         '05-D/C
                        SQL = "  SELECT DISTINCT V.Documento AS Documento FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
                        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
                        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                        SQL = SQL + " AND   L.Lote = " + MSqlStr(TblCons_I200("Lote")) + Chr(13)
                        SQL = SQL + " AND   L.Data  = " + MSqlDat(TblCons_I200("Data")) + Chr(13)
                        SQL = SQL + " AND   TRIM(V.Documento) IS NOT NULL" + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        Docs = ""
                        If Not (TblCons.EOF) Then
                            TblCons.MoveFirst
                            While Not (TblCons.EOF)
                                Docs = Docs + MNull(TblCons("Documento")) + " "
                                TblCons.MoveNext
                            Wend
                        End If
                        Docs = Trim(MLimpaCpo(Docs, 230))
                        Print #1, Left(Docs, 230); "|";                                                                             '06-DOCUMENTOS
                        Print #1, TblCons_I250("CodHistorico"); "|";                                                                '07-COD.HISTORICO/TIPOMOVIMENTO
                        Print #1, MChrDos(TblCons_I250("Historico")); "|";                                                          '08-HISTORICO
                        Print #1, "|"                                                                                               '09-COD.PARTIDA
                        RI = RI + 1
                        RI250 = RI250 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        DocsOk = True
                    End If
                    '************************************************************************************************************
                    If TblCons_I250("Credite") <> "00000000000-0" Then
                        Print #1, "|";
                        Print #1, "I250"; "|";                                                                                      '01-TIPO
                        Print #1, TblCons_I250("Credite"); "|";                                                                     '02-CLASSIFICACAO
                        Print #1, "|";                                                                                              '03-CCUSTO
                        Print #1, Trim(PFormat(TblCons_I250("Valor"), "9999999999#,##")); "|";                                      '04-VALOR
                        Print #1, "C"; "|";                                                                                         '05-D/C
                        If DocsOk = False Then
                            SQL = "  SELECT DISTINCT V.Documento AS Documento FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
                            SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
                            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   L.Lote = " + MSqlStr(TblCons_I200("Lote")) + Chr(13)
                            SQL = SQL + " AND   L.Data  = " + MSqlDat(TblCons_I200("Data")) + Chr(13)
                            SQL = SQL + " AND   TRIM(V.Documento) IS NOT NULL" + Chr(13)
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            Docs = ""
                            If Not (TblCons.EOF) Then
                                TblCons.MoveFirst
                                While Not (TblCons.EOF)
                                    Docs = Docs + MNull(TblCons("Documento")) + " "
                                    TblCons.MoveNext
                                Wend
                            End If
                            Docs = Trim(MLimpaCpo(Docs, 230))
                        End If
                        Print #1, Left(Docs, 230); "|";                                                                             '06-DOCUMENTOS
                        Print #1, TblCons_I250("CodHistorico"); "|";                                                                '07-COD.HISTORICO/TIPOMOVIMENTO
                        Print #1, Left(MChrDos(TblCons_I250("Historico")), 130); "|";                                               '08-HISTORICO
                        Print #1, "|"                                                                                               '09-COD.PARTIDA
                        RI = RI + 1
                        RI250 = RI250 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
1000
                    TblCons_I250.MoveNext
                Wend
            End If
            Set TblCons_I250 = Nothing
            TblCons_I200.MoveNext
        Wend
    End If
    Set TblCons_I200 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 130
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I350()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I350 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I350 "
    LblMns.Caption = "SALDOS DA APURAÇÃO": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Data " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " AND   Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " GROUP BY Data" + Chr(13)
    SQL = SQL + " ORDER BY Data"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '********************************************************************************************************************
    Set TblCons_I350 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I350.EOF) Then
        TblCons_I350.MoveFirst
        While Not (TblCons_I350.EOF)
            '********************************************************************************************************************
            LblMns.Caption = "SALDOS - " + Format(TblCons_I350("Data"), "DDMMYYYY"): DoEvents: DoEvents
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "I350"; "|";                                                                                               '01-TIPO
            Print #1, Format(TblCons_I350("Data"), "DDMMYYYY"); "|"                                                              '02-DATA BALANCETE
            RI = RI + 1
            RI350 = RI350 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT * FROM " + Chr(13)
            SQL = SQL + "(" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Debite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + " UNION " + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " ORDER BY Classificacao"
            '********************************************************************************************************************
            Set TblCons_I355 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I355.EOF) Then
                TblCons_I355.MoveFirst
                While Not (TblCons_I355.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT SUM(TotalDebito) AS TotalDebito,SUM(TotalCredito) AS TotalCredito FROM" + Chr(13)
                    SQL = SQL + " (" + Chr(13)
                    SQL = SQL + "   SELECT SUM(Valor) AS TotalDebito,0 AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Debite = " + MSqlStr(Mid(TblCons_I355("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + "   UNION ALL" + Chr(13)
                    SQL = SQL + "   SELECT  0 AS TotalDebito,SUM(Valor) AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Credite = " + MSqlStr(Mid(TblCons_I355("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + " )" + Chr(13)
                    '*************************************************************************************************************
                    Set TblCons_I355Tot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons_I355Tot.EOF) Then
                        TblCons_I355Tot.MoveFirst
                        While Not (TblCons_I355Tot.EOF)
                            '******************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
                            SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   Classificacao =  " + MSqlStr(TblCons_I355("Classificacao")) + Chr(13)
                            SQL = SQL + " AND   MesAno =  " + MSqlStr(Format(TblCons_I350("Data"), "MMYY"))
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            SaldoFinal = MVal(TblCons("SaldoFinal")) + MVal(TblCons_I355Tot("TotalDebito")) - MVal(TblCons_I355Tot("TotalCredito"))
                            Set TblCons = Nothing
                            '******************************************************************************************************
                            Print #1, "|";
                            Print #1, "I355"; "|";                                                                                    '01-TIPO
                            Print #1, TblCons_I355("Classificacao"); "|";                                                             '02-CLASSIFICACAO
                            Print #1, "|";                                                                                            '03-CCUSTO
                            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                          '04-VALOR FINAL
                            Print #1, MDC(SaldoFinal); "|"                                                                            '05-D/C
                            '******************************************************************************************************
                            RI = RI + 1
                            RI355 = RI355 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '******************************************************************************************************
                            TblCons_I355Tot.MoveNext
                            '******************************************************************************************************
                        Wend
                    End If
                    Set TblCons_I355Tot = Nothing
                    TblCons_I355.MoveNext
                Wend
            End If
            Set TblCons_I355 = Nothing
            TblCons_I350.MoveNext
        Wend
    End If
    Set TblCons_I350 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RI); "|"                                                                                                      '02-QUANTIDADE BLOCO I
    '****************************************************************************************************************************
    RI990 = RI990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J001 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J001"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|"                                                                                                           '02-0 COM MOVIMENTO
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ001 = RJ001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J930()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J930 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J930"; "|";                                                                                                       '01-TIPO
    Print #1, TxtContabilista; "|";                                                                                              '02-SIGNATARIO
    Print #1, TxtCnpjCpf; "|";                                                                                                   '03-CNPJCPF
    Print #1, TxtQualificacao; "|";                                                                                              '04-QUALIFICACAO
    Print #1, TxtQualificacaoCod; "|";                                                                                           '05-QUALIFICACAOCOD
    Print #1, TxtCrc; "|"                                                                                                        '06-CRC
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ930 = RJ930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO J930 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J930"; "|";                                                                                                       '01-TIPO
    Print #1, TxtNomeDiretor; "|";                                                                                               '02-SIGNATARIO
    Print #1, TxtCpfDiretor; "|";                                                                                                '03-CNPJCPF
    Print #1, TxtQualificacaoDiretor; "|";                                                                                       '04-QUALIFICACAO
    Print #1, TxtQualificacaoCodDiretor; "|";                                                                                    '05-QUALIFICACAOCOD
    Print #1, "|"                                                                                                                '06-CRC
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ930 = RJ930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RJ); "|"                                                                                                      '02-QUANTIDADE BLOCO J
    '****************************************************************************************************************************
    RJ990 = RJ990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_M001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M001 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M001"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|"                                                                                                           '02-0 COM MOVIMENTO
    '****************************************************************************************************************************
    RM = RM + 1
    RM001 = RM001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_M020()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M020 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M020"; "|";                                                                                                       '01-TIPO
    Print #1, "10"; "|";                                                                                                         '02-QUALIFICAÇÃO 10-PJ em geral
    Print #1, "0"; "|";                                                                                                          '03-TIPO DE ESCRITURAÇÃO 0-Original
    Print #1, "|";                                                                                                               '04-NÚMERO DO RECIBO ANTERIOR
    Print #1, "|";                                                                                                               '05-CAMPO CALCULADO PELO SISTEMA
    Print #1, "|";                                                                                                               '06-SITUAÇÃO DO SALDO DA ESCRITURAÇÃO DO PERÍODO ANTERIOR
    Print #1, "|";                                                                                                               '07-INDICATIVO DE PERMISSÃO
    If OptPeriodo(0).Value = True Then
        Print #1, "A"; "|";                                                                                                      '08-FORMA DE APURAÇÃO
        Print #1, "1"; "|";                                                                                                      '09-FORMA DE TRIBUTAÇÃO 1-Real
        Print #1, "|";                                                                                                           '10-TRIMESTRE DE LUCRO ARBITRADO
        Print #1, "|"                                                                                                          '11-VETOR POSICIONAL
    Else
        Print #1, "T"; "|";                                                                                                      '08-FORMA DE APURAÇÃO
        Print #1, "1"; "|";                                                                                                      '09-FORMA DE TRIBUTAÇÃO 1-Real
        Print #1, "|";                                                                                                           '10-TRIMESTRE DE LUCRO ARBITRADO
        Print #1, ; "1111"; "|"                                                                                                  '11-VETOR POSICIONAL
    End If
    '****************************************************************************************************************************
    RM = RM + 1
    RM020 = RM020 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_M030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M030 ****************************************************************
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        DataBase = "12" + Right(TblWorkEmp("Data"), 2)
        SQL = "SELECT SUM(Debito) AS Debito, SUM(Credito) AS Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SaldoDebito = TblCons("Debito")
        SaldoCredito = TblCons("Credito")
        Set TblCons = Nothing
        SaldoFinal = SaldoCredito - SaldoDebito
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "M030"; "|";                                                                                                       '01-TIPO
        Print #1, "A00"; "|";                                                                                                        '02-PERÍODO APURAÇÃO-A00- Anual
        Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                             '03-RESULTADO DO PERÍODO
        If SaldoFinal < 0 Then
           Print #1, ; "D|"                                                                                                          '04-SITUAÇÃO DO RESULTADO DO PERÍODO
        Else
           Print #1, ; "C|"
        End If
        '****************************************************************************************************************************
        RM = RM + 1
        RM030 = RM030 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    Else
        DataBase = "03" + Right(TblWorkEmp("Data"), 2)
        SQL = "SELECT SUM(Debito) AS Debito, SUM(Credito) AS Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SaldoDebito = TblCons("Debito")
        SaldoCredito = TblCons("Credito")
        Set TblCons = Nothing
        SaldoFinal = SaldoCredito - SaldoDebito
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "M030"; "|";                                                                                                       '01-TIPO
        Print #1, "T01"; "|";                                                                                                        '02-PERÍODO APURAÇÃO-A00- Anual
        Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                             '03-RESULTADO DO PERÍODO
        If SaldoFinal < 0 Then
           Print #1, ; "D|"                                                                                                          '04-SITUAÇÃO DO RESULTADO DO PERÍODO
        Else
           Print #1, ; "C|"
        End If
        '****************************************************************************************************************************
        RM = RM + 1
        RM030 = RM030 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '****************************************************************************************************************************
        DataBase = "06" + Right(TblWorkEmp("Data"), 2)
        SQL = "SELECT SUM(Debito) AS Debito, SUM(Credito) AS Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SaldoDebito = TblCons("Debito")
        SaldoCredito = TblCons("Credito")
        Set TblCons = Nothing
        SaldoFinal = SaldoCredito - SaldoDebito
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "M030"; "|";                                                                                                       '01-TIPO
        Print #1, "T02"; "|";                                                                                                        '02-PERÍODO APURAÇÃO-A00- Anual
        Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                             '03-RESULTADO DO PERÍODO
        If SaldoFinal < 0 Then
           Print #1, ; "D|"                                                                                                          '04-SITUAÇÃO DO RESULTADO DO PERÍODO
        Else
           Print #1, ; "C|"
        End If
        '****************************************************************************************************************************
        RM = RM + 1
        RM030 = RM030 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '****************************************************************************************************************************
        DataBase = "09" + Right(TblWorkEmp("Data"), 2)
        SQL = "SELECT SUM(Debito) AS Debito, SUM(Credito) AS Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SaldoDebito = TblCons("Debito")
        SaldoCredito = TblCons("Credito")
        Set TblCons = Nothing
        SaldoFinal = SaldoCredito - SaldoDebito
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "M030"; "|";                                                                                                       '01-TIPO
        Print #1, "T03"; "|";                                                                                                        '02-PERÍODO APURAÇÃO-A00- Anual
        Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                             '03-RESULTADO DO PERÍODO
        If SaldoFinal < 0 Then
           Print #1, ; "D|"                                                                                                          '04-SITUAÇÃO DO RESULTADO DO PERÍODO
        Else
           Print #1, ; "C|"
        End If
        '****************************************************************************************************************************
        RM = RM + 1
        RM030 = RM030 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '****************************************************************************************************************************
        DataBase = "12" + Right(TblWorkEmp("Data"), 2)
        SQL = "SELECT SUM(Debito) AS Debito, SUM(Credito) AS Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtConta) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SaldoDebito = TblCons("Debito")
        SaldoCredito = TblCons("Credito")
        Set TblCons = Nothing
        SaldoFinal = SaldoCredito - SaldoDebito
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "M030"; "|";                                                                                                       '01-TIPO
        Print #1, "T04"; "|";                                                                                                        '02-PERÍODO APURAÇÃO-A00- Anual
        Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                             '03-RESULTADO DO PERÍODO
        If SaldoFinal < 0 Then
           Print #1, ; "D|"                                                                                                          '04-SITUAÇÃO DO RESULTADO DO PERÍODO
        Else
           Print #1, ; "C|"
        End If
        '****************************************************************************************************************************
        RM = RM + 1
        RM030 = RM030 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '****************************************************************************************************************************
    End If
End Sub
Private Sub Registro_M990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RM); "|"                                                                                                      '02-QUANTIDADE BLOCO M
    '****************************************************************************************************************************
    RM990 = RM990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_9001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9001 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9001"; "|";                                                                                                       'TIPO
    Print #1, "0"; "|"                                                                                                           '0 COM MOVIMENTO
    '****************************************************************************************************************************
    R9001 = R9001 + 1
    R9900 = R9900 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9900 ****************************************************************
    '****************************************************************************************************************************
    If R0000 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0000"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0000, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    If RI050 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I050"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI050, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI051 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I051"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI051, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI075 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I075"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI075, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
     If RI150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I150"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
     If RI155 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I155"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI155, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
     If RI156 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I156"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI156, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
     If RI200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I200"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI250 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I250"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI250, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI350 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I350"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI350, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI355 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I355"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI355, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ930 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J930"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ930, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    If RM020 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M020"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM020, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    If RM030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M030"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9900/9001 ***********************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9900"; "|";                                                                                                       'TIPO
    Print #1, "9001"; "|";                                                                                                       'REGISTRO
    Print #1, Trim(PFormat(1, "99999999999999")); "|"                                                                            'TOTAL
    '****************************************************************************************************************************
    T9 = T9 + 1
    R9900 = R9900 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9900/9900 ***********************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9900"; "|";                                                                                                       'TIPO
    Print #1, "9900"; "|";                                                                                                       'REGISTRO
    Print #1, Trim(PFormat(T9 + 2, "99999999999999")); "|"                                                                         'TOTAL
    '****************************************************************************************************************************
    T9 = T9 + 1
    R9900 = R9900 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9900/9990 ***********************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9900"; "|";                                                                                                       'TIPO
    Print #1, "9990"; "|";                                                                                                       'REGISTRO
    Print #1, Trim(PFormat(1, "99999999999999")); "|"                                                                            'TOTAL
    '****************************************************************************************************************************
    T9 = T9 + 1
    R9900 = R9900 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9900/9999 ***********************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9900"; "|";                                                                                                       'TIPO
    Print #1, "9999"; "|";                                                                                                       'REGISTRO
    Print #1, Trim(PFormat(1, "99999999999999")); "|"                                                                            'TOTAL
    '****************************************************************************************************************************
    T9 = T9 + 1
    R9900 = R9900 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9990 ****************************************************************
    '****************************************************************************************************************************
    T9 = T9 + 1
    Print #1, "|";
    Print #1, "9990"; "|";                                                                                                       'TIPO
    Print #1, CStr(T9 + 1); "|"                                                                                                  'TOTAL
    '****************************************************************************************************************************
    T9 = T9 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9999 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "9999"; "|";                                                                                                       'TIPO
    Print #1, CStr(R9999); "|"                                                                                                   'TOTAL
    AnalisaLinha
End Sub
Private Sub AnalisaLinha()
    Linha = Linha + 1
    If Int(Timer - Linha_Timer) <= 0.5 Then Exit Sub
    Linha_Timer = Timer
    LblLinha = "L:" + CStr(Linha)
    If Linha = LinhaAnalise Then MsgBox "Linha:" + CStr(Linha), vbExclamation, "Atenção"
End Sub
Private Sub CmdTeste_Click()
    Arq = PastaLinner + "Video"
    Open Arq For Output As #1
    '----------------------------------------------------------------------------
    Print #1, "INCONSISTÊNCIAS ENCONTRADAS NO PLANO DE CONTAS DA EMPRESA : " + TblWorkEmp("Empresa") + " - " + TblWorkEmp("Fantasia") + "       REALIZADO : " + CStr(Date) + " " + CStr(Time)
    Print #1,
    Print #1, "Redutor   Classificacao       Sped                Descricao                                         Ocorrência"
    Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------"
    '----------------------------------------------------------------------------
    SQL = " SELECT Redutor,Classificacao,Sped,Descricao" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Conta IS NULL"
    SQL = SQL + " AND   Redutor IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                   WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Credite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                   WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Print #1, MLeftSt(TblCons("Redutor"), 10);
            Print #1, MLeftSt(TblCons("Classificacao"), 20);
            Print #1, MLeftSt(TblCons("Sped"), 20);
            Print #1, MLeftSt(TblCons("Descricao"), 50);
            Print #1, "CONTA SEM NATUREZA"
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '----------------------------------------------------------------------------
    SQL = " SELECT Redutor,Classificacao,Sped,Descricao" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Sped IS NULL"
    SQL = SQL + " AND   Redutor IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                   WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Credite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                   WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Print #1, MLeftSt(TblCons("Redutor"), 10);
            Print #1, MLeftSt(TblCons("Classificacao"), 20);
            Print #1, MLeftSt(TblCons("Sped"), 20);
            Print #1, MLeftSt(TblCons("Descricao"), 50);
            Print #1, "CONTA NÃO RELACIONADA NO PLANO REFERÊNCIAL"
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '----------------------------------------------------------------------------
    SQL = " SELECT P.Redutor,P.Classificacao,P.Sped,P.Descricao,S.Final" + Chr(13)
    SQL = SQL + " FROM ContPlano P,ContSpedPlano S" + Chr(13)
    SQL = SQL + " WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Redutor IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                     WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                     AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                     UNION" + Chr(13)
    SQL = SQL + "                     SELECT Credite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                     WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                     AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   P.Sped = S.Classificacao"
    SQL = SQL + " AND   S.Final IS NOT NULL"
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Print #1, MLeftSt(TblCons("Redutor"), 10);
            Print #1, MLeftSt(TblCons("Classificacao"), 20);
            Print #1, MLeftSt(TblCons("Sped"), 20);
            Print #1, MLeftSt(TblCons("Descricao"), 50);
            Print #1, "CONTA REFERÊNCIAL VENCIDA EM " + PFormat(TblCons("Final"), "##/##/####")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '----------------------------------------------------------------------------
    SQL = " SELECT P.Redutor,P.Classificacao,P.Sped,P.Descricao,P.Conta" + Chr(13)
    SQL = SQL + " FROM ContPlano P,ContSpedPlano S" + Chr(13)
    SQL = SQL + " WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Redutor IN (SELECT Debite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                     WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                     AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                     UNION" + Chr(13)
    SQL = SQL + "                     SELECT Credite FROM ContLancamento" + Chr(13)
    SQL = SQL + "                     WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                     AND    Data BETWEEN " + MSqlDat("01/01/20" + Right(TblWorkEmp("Data"), 2)) + " AND " + MSqlDat("31/12/20" + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   P.Sped = S.Classificacao"
    SQL = SQL + " AND   SUBSTR(P.Conta,2,1) <> SUBSTR(P.Sped,1,1)"
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Print #1, MLeftSt(TblCons("Redutor"), 10);
            Print #1, MLeftSt(TblCons("Classificacao"), 20);
            Print #1, MLeftSt(TblCons("Sped"), 20);
            Print #1, MLeftSt(TblCons("Descricao"), 50);
            Print #1, "NATUREZA " + TblCons("Conta") + " PROVALVEMENTE INVALIDA"
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------"
    Close
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtArquivo
    FrmCaminho.Show
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



