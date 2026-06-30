VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmContSped 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerador do Sped Contábil"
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
   Icon            =   "FrmContSped.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.OptionButton OptDesCentralizado 
      Caption         =   "Descentralizado"
      CausesValidation=   0   'False
      Height          =   225
      Index           =   0
      Left            =   2160
      TabIndex        =   56
      Top             =   3580
      Width           =   1575
   End
   Begin VB.OptionButton OptCentralizado 
      Caption         =   "Centralizado"
      Height          =   225
      Index           =   5
      Left            =   2160
      TabIndex        =   57
      Top             =   3180
      Value           =   -1  'True
      Width           =   1575
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   25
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
         TabIndex        =   58
         Top             =   5880
         Width           =   385
      End
      Begin VBUProgressBarControl.VBUProgress XTermometro 
         Height          =   345
         Left            =   4100
         Top             =   5160
         Visible         =   0   'False
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   609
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
         Picture         =   "FrmContSped.frx":08CA
         FillStyle       =   1
         Value           =   50
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   135
         Left            =   4100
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
         FillColor       =   49152
         Picture         =   "FrmContSped.frx":08E6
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
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   3435
         Left            =   3960
         TabIndex        =   37
         Top             =   1680
         Width           =   7455
         Begin VB.TextBox TxtQualifCodDiretor 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6540
            MaxLength       =   3
            TabIndex        =   18
            Top             =   2715
            Width           =   780
         End
         Begin VB.TextBox TxtComplemento 
            Height          =   315
            Left            =   4450
            TabIndex        =   14
            Top             =   2010
            Width           =   2880
         End
         Begin VB.TextBox TxtCpfDiretor 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5670
            MaxLength       =   11
            TabIndex        =   16
            Top             =   2370
            Width           =   1680
         End
         Begin VB.TextBox TxtQualificacaoCod 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6540
            MaxLength       =   3
            TabIndex        =   20
            Top             =   3060
            Width           =   780
         End
         Begin VB.TextBox TxtQualificacao 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   19
            Top             =   3060
            Width           =   3150
         End
         Begin VB.TextBox TxtContabilista 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   3
            Top             =   255
            Width           =   6000
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   4
            Top             =   615
            Width           =   1680
         End
         Begin VB.TextBox TxtIeRg 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6000
            MaxLength       =   11
            TabIndex        =   5
            Top             =   615
            Width           =   1350
         End
         Begin VB.TextBox TxtCrc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   6
            Top             =   960
            Width           =   1450
         End
         Begin VB.TextBox TxtCep 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   8
            TabIndex        =   9
            Top             =   1305
            Width           =   1000
         End
         Begin VB.TextBox TxtEndereco 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   11
            Top             =   1665
            Width           =   5070
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6420
            MaxLength       =   5
            TabIndex        =   12
            Top             =   1665
            Width           =   880
         End
         Begin VB.TextBox TxtNomeDiretor 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   15
            Top             =   2355
            Width           =   3780
         End
         Begin VB.TextBox TxtBairro 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   13
            Top             =   2010
            Width           =   3120
         End
         Begin VB.TextBox TxtFone 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3660
            MaxLength       =   12
            TabIndex        =   7
            Top             =   960
            Width           =   1450
         End
         Begin VB.TextBox TxtFax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5880
            MaxLength       =   12
            TabIndex        =   8
            Top             =   990
            Width           =   1450
         End
         Begin VB.TextBox TxtEmail 
            Height          =   315
            Left            =   1350
            MaxLength       =   60
            TabIndex        =   17
            Top             =   2715
            Width           =   3780
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qual Diretor :"
            Height          =   210
            Left            =   5250
            TabIndex        =   54
            Top             =   2715
            Width           =   1275
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   5250
            TabIndex        =   48
            Top             =   2430
            Width           =   345
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qualificação :"
            Height          =   210
            Left            =   4905
            TabIndex        =   51
            Top             =   3060
            Width           =   1320
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Qualificação :"
            Height          =   210
            Left            =   150
            TabIndex        =   50
            Top             =   3060
            Width           =   990
         End
         Begin VB.Label LblContabilista 
            AutoSize        =   -1  'True
            Caption         =   "&Contabilista :"
            Height          =   210
            Left            =   150
            TabIndex        =   38
            Top             =   255
            Width           =   915
         End
         Begin VB.Label LblCnpjCpf 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   150
            TabIndex        =   39
            Top             =   630
            Width           =   345
         End
         Begin VB.Label LblIeRg 
            AutoSize        =   -1  'True
            Caption         =   "&Inscr.Est./Rg :"
            Height          =   210
            Left            =   4905
            TabIndex        =   40
            Top             =   615
            Width           =   1005
         End
         Begin VB.Label LblCrc 
            AutoSize        =   -1  'True
            Caption         =   "&Crc :"
            Height          =   210
            Left            =   150
            TabIndex        =   41
            Top             =   990
            Width           =   345
         End
         Begin VB.Label LblCep 
            AutoSize        =   -1  'True
            Caption         =   "&Cep :"
            Height          =   210
            Left            =   150
            TabIndex        =   44
            Top             =   1305
            Width           =   375
         End
         Begin VB.Label LblCepDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2355
            TabIndex        =   10
            Top             =   1305
            Width           =   4965
         End
         Begin VB.Label LblEndereco 
            AutoSize        =   -1  'True
            Caption         =   "&Endereço :"
            Height          =   210
            Left            =   150
            TabIndex        =   45
            Top             =   1665
            Width           =   780
         End
         Begin VB.Label LblDiretor 
            AutoSize        =   -1  'True
            Caption         =   "&Diretor :"
            Height          =   210
            Left            =   150
            TabIndex        =   47
            Top             =   2355
            Width           =   570
         End
         Begin VB.Label LblBairro 
            AutoSize        =   -1  'True
            Caption         =   "&Bairro :"
            Height          =   210
            Left            =   150
            TabIndex        =   46
            Top             =   2010
            Width           =   525
         End
         Begin VB.Label LblFone 
            AutoSize        =   -1  'True
            Caption         =   "&Fone :"
            Height          =   210
            Left            =   3090
            TabIndex        =   42
            Top             =   990
            Width           =   450
         End
         Begin VB.Label LblFax 
            AutoSize        =   -1  'True
            Caption         =   "&Fax :"
            Height          =   210
            Left            =   5220
            TabIndex        =   43
            Top             =   1050
            Width           =   360
         End
         Begin VB.Label LblEmail 
            AutoSize        =   -1  'True
            Caption         =   "&Email :"
            Height          =   210
            Left            =   150
            TabIndex        =   49
            Top             =   2715
            Width           =   450
         End
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   4100
         TabIndex        =   22
         Top             =   5850
         Width           =   4770
      End
      Begin VB.Frame Frame2 
         Height          =   5190
         Left            =   50
         TabIndex        =   26
         Top             =   180
         Width           =   3850
         Begin VB.TextBox TxtNumLiv 
            Height          =   315
            Left            =   1935
            TabIndex        =   60
            ToolTipText     =   "Número da Ordem do Livro Diario."
            Top             =   4000
            Width           =   720
         End
         Begin VB.Frame Frame4 
            Caption         =   "ESCRITURAÇÃO"
            ForeColor       =   &H000000C0&
            Height          =   1275
            Left            =   2040
            TabIndex        =   55
            Top             =   2580
            Width           =   1695
         End
         Begin VB.Frame Frame3 
            Caption         =   "TIPO DO DIÁRIO"
            ForeColor       =   &H000000C0&
            Height          =   1275
            Index           =   0
            Left            =   120
            TabIndex        =   29
            Top             =   2580
            Width           =   1875
            Begin VB.OptionButton OptDiario 
               Caption         =   "Tipo Balancete (B)"
               Enabled         =   0   'False
               ForeColor       =   &H00808080&
               Height          =   225
               Index           =   3
               Left            =   100
               TabIndex        =   32
               Top             =   800
               Width           =   1700
            End
            Begin VB.OptionButton OptDiario 
               Caption         =   "Independente (Z)"
               Enabled         =   0   'False
               ForeColor       =   &H00808080&
               Height          =   225
               Index           =   4
               Left            =   100
               TabIndex        =   33
               Top             =   1000
               Width           =   1700
            End
            Begin VB.OptionButton OptDiario 
               Caption         =   "Resumido (A)"
               Enabled         =   0   'False
               ForeColor       =   &H00808080&
               Height          =   225
               Index           =   2
               Left            =   100
               TabIndex        =   31
               Top             =   600
               Width           =   1700
            End
            Begin VB.OptionButton OptDiario 
               Caption         =   "Razão Auxiliar(R)"
               Enabled         =   0   'False
               ForeColor       =   &H00808080&
               Height          =   225
               Index           =   1
               Left            =   100
               TabIndex        =   30
               Top             =   400
               Width           =   1700
            End
            Begin VB.OptionButton OptDiario 
               Caption         =   "Completo (G)"
               Height          =   225
               Index           =   0
               Left            =   120
               TabIndex        =   2
               Top             =   180
               Value           =   -1  'True
               Width           =   1700
            End
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3015
            MaxLength       =   4
            TabIndex        =   1
            Top             =   4425
            Width           =   720
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1935
            MaxLength       =   4
            TabIndex        =   0
            Top             =   4425
            Width           =   720
         End
         Begin VB.Label Label8 
            Caption         =   "Número do Livro:"
            Height          =   255
            Left            =   380
            TabIndex        =   59
            Top             =   4060
            Width           =   1335
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   30
            TabIndex        =   52
            Top             =   4770
            Width           =   3765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2775
            TabIndex        =   28
            Top             =   4440
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo (MMAA) :"
            Height          =   210
            Left            =   360
            TabIndex        =   27
            Top             =   4440
            Width           =   1275
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2205
            Left            =   300
            Picture         =   "FrmContSped.frx":0902
            Stretch         =   -1  'True
            Top             =   250
            Width           =   3255
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   90
         Top             =   5880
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
         TabIndex        =   23
         ToolTipText     =   "Sair"
         Top             =   5640
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContSped.frx":DAD0
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   765
         Left            =   45
         TabIndex        =   21
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5490
         Width           =   3855
         _Version        =   65536
         _ExtentX        =   6800
         _ExtentY        =   1349
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmContSped.frx":DDEA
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
         TabIndex        =   53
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
         Left            =   7455
         TabIndex        =   35
         Top             =   960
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
         Left            =   7455
         TabIndex        =   34
         Top             =   270
         Width           =   3900
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   1350
         Left            =   3945
         Picture         =   "FrmContSped.frx":E104
         Stretch         =   -1  'True
         Top             =   270
         Width           =   3435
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
         Left            =   7450
         TabIndex        =   36
         Top             =   1290
         Width           =   3900
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4100
         TabIndex        =   24
         Top             =   5640
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmContSped"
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
Dim E0
Dim H0
Dim R0


Dim R0000
Dim R0001
Dim R0007
Dim R0020
Dim R0990
Dim R1001
Dim R1990
Dim R9001
Dim R9900
Dim R9990
Dim R9999
Dim RI
Dim RI001
Dim RI010
Dim RI012
Dim RI015
Dim RI020
Dim RI030
Dim RI050
Dim RI051
Dim RI052
Dim RI075
Dim RI100
Dim RI150
Dim RI155
Dim RI200
Dim RI250
Dim RI300
Dim RI310
Dim RI350
Dim RI355
Dim RI500
Dim RI510
Dim RI990
Dim RJ
Dim RJ001
Dim RJ005
Dim RJ100
Dim RJ150
Dim RJ800
Dim RJ900
Dim RJ930
Dim RJ990
Dim T1
Dim T9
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
    TxtArquivo = UCase("F:\SPED\CONT" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("CONT" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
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
    TxtDataInicio = Format(TblWorkEmp("Data"), "MMYY")
    TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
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
        '************Alteração Código Qualificação Diretor Renato 14/07/2011********************************************
        If Not (IsNull(TblContContador("QualifCodDiretor"))) Then TxtQualifCodDiretor = Trim(TblContContador("QualifCodDiretor")) Else TxtQualifCodDiretor = ""
        If Not (IsNull(TblContContador("Qualificacao"))) Then TxtQualificacao = Trim(TblContContador("Qualificacao")) Else TxtQualificacao = ""
        If Not (IsNull(TblContContador("QualificacaoCod"))) Then TxtQualificacaoCod = Trim(TblContContador("QualificacaoCod")) Else TxtQualificacaoCod = ""
    End If
    DescricaoCep
End Sub
Private Sub GravarContador()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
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
    NCpo = NCpo + 1: Cpo(NCpo) = "QualifCodDiretor": CpoTxt(NCpo) = TxtQualifCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualificacao": CpoTxt(NCpo) = TxtQualificacao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCod": CpoTxt(NCpo) = TxtQualificacaoCod: CpoMas(NCpo) = "A3"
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
Private Sub TxtNumLiv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumLiv_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{TAB}"
       Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualifCodDiretor_GotFocus()
    TxtQualifCodDiretor.SelStart = 0
    TxtQualifCodDiretor.SelLength = Len(TxtQualifCodDiretor)
    TxtQualifCodDiretor.BackColor = &H80000016
End Sub
Private Sub TxtQualifCodDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualifCodDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualifCodDiretor_LostFocus()
    TxtQualifCodDiretor.BackColor = &H80000005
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
Private Sub CmdImpOK_Click()
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    If TxtNumLiv = "" Then TxtNumLiv.SetFocus: Exit Sub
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
    E0 = 1
    H0 = 1
    R0 = 1
    R0000 = 0
    R0001 = 0
    R0007 = 0
    R0020 = 0
    R0990 = 0
    R1001 = 0
    R1990 = 0
    R9001 = 0
    R9900 = 0
    R9990 = 0
    R9999 = 1
    RI = 0
    RI001 = 0
    RI010 = 0
    RI012 = 0
    RI015 = 0
    RI020 = 0
    RI030 = 0
    RI050 = 0
    RI051 = 0
    RI052 = 0
    RI075 = 0
    RI100 = 0
    RI150 = 0
    RI155 = 0
    RI200 = 0
    RI250 = 0
    RI300 = 0
    RI310 = 0
    RI350 = 0
    RI355 = 0
    RI500 = 0
    RI510 = 0
    RI990 = 0
    RJ = 1
    RJ001 = 0
    RJ005 = 0
    RJ100 = 0
    RJ150 = 0
    RJ800 = 0
    RJ900 = 0
    RJ930 = 0
    RJ990 = 0
    T1 = 1
    T9 = 1
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 410
    DoEvents
    '****************************************************************************************************************************
    XTermometro.Visible = True: LblLinha.Visible = True
    '****************************************************************************************************************************
   'CriarSaldoTmp
    Registro_0000
    Registro_0001
    Registro_0007
    If OptDesCentralizado(0) = True Then
        Registro_0020
    End If
    Registro_0150   ' PARTICIPANTE NÃO MANDAR
    Registro_0180   ' RELACIONAMENTO DO PARTICIPANTE NÃO MANDAR
    Registro_0990
    Registro_I001
    Registro_I010
    Registro_I012
    Registro_I015
    Registro_I020    'DADOS AUXILIARES NAO MANDAR
    Registro_I030
    Registro_I050    'I051 O052 FILHO
    Registro_I075
    Registro_I100    'C.CUSTO NAO MANDAR
    Registro_I150    'I155 É FILHO
    Registro_I200    'I250 É FILHO
    Registro_I300
    Registro_I350    'I355 É FILHO
    Registro_I500    'I510 É FILHO  RAZAO AUXILIAR NÃO MANDAR
    Registro_I550    'I555 É FILHO  RAZAO AUXILIAR NÃO MANDAR
    Registro_I990
    Registro_J001
    Registro_J005
    Registro_J100
    Registro_J150
    Registro_J800
    Registro_J900
    Registro_J930
    Registro_J990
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
Private Sub CriarSaldoTmp()
    Me.Caption = "Saldos : ANALISANDO SALDOS "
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
    MesBase = TxtDataInicio
    While (MesBase <> TxtDataTermino)
        MesBase = MDataPrx(MesBase)
        '************************************************************************************************************************
        Me.Caption = "Saldos : ANALISANDO SALDOS "
        LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + MesBase: DoEvents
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
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 10
    DoEvents
    '****************************************************************************************************************************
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
    Print #1, "LECD"; "|";                                                                                                       '02-TEXTO FIXO CONTENDO "LECD".
    Print #1, Replace(DataInicio, "/", ""); "|";                                                                                 '03-INICIO
    Print #1, Replace(DataTermino, "/", ""); "|";                                                                                '04-TERMINO
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '05-NOME
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '06-CNPJCPF
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '07-UF
    Print #1, TblConsEmpresa("IE"); "|";                                                                                         '09-IE
    Print #1, CodigoMunicipio; "|";                                                                                              '10-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '11-I.MUNICIPAL
    Print #1, "|"                                                                                                                '12-INDICADOR DE SITUAÇÃO ESPECIAL
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0000 = R0000 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0001 "
    LblMns.Caption = "REGISTRO 0001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0001"; "|";                                                                                                       'TIPO
    Print #1, "0"; "|"                                                                                                           'DADOS INFORMATDOS 0 SIM/1 NÃO
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0001 = R0001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0007()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0007 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0007 "
    LblMns.Caption = "REGISTRO 0007": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0007"; "|";                                                                                                       '01-TIPO
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '02-UF EMPRESA
    Print #1, TblConsEmpresa("IE"); "|"                                                                                          '03-IE
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0007 = R0007 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0020()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0020 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0020 "
    LblMns.Caption = "REGISTRO 0020": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0020"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|";                                                                                                          '02-INDICADOR DESCENTRALIZAÇÃO - 0 MATRIZ 1- FILIAL
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '03-CNPJCPF
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '04-UF EMPRESA
    Print #1, TblConsEmpresa("IE"); "|";                                                                                         '05-IE
    Print #1, CodigoMunicipio; "|";                                                                                              '06-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '07-I.MUNICIPAL
    Print #1, TblConsLivEmpresa("JuntaComercial"); "|"                                                                           '08-JUNTA COMERCIAL
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0020 = R0020 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0150 ****************************************************************
    '****************************************************************************************************************************
    '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR *******************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
End Sub
Private Sub Registro_0180()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0180 ****************************************************************
    '****************************************************************************************************************************
    '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR *******************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
End Sub
Private Sub Registro_0990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(R0); "|"                                                                                                      '02-QUANTIDADE BLOCO 0
    '****************************************************************************************************************************
    RI = RI + 1
    R0990 = R0990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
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
    Print #1, "I001"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|"                                                                                                           '02-DADOS INFORMATDOS 0 SIM/1 NÃO
    '****************************************************************************************************************************
    RI = RI + 1
    RI001 = RI001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I010 "
    LblMns.Caption = "REGISTRO I010": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I010"; "|";                                                                                                       '01-TIPO
    For A = 0 To 4
        If OptDiario(A).Value = True Then
           Print #1, Trim(Replace(MRight(OptDiario(A).Caption, "("), ")", "")); "|";                                             '02- TIPO DO DIARIO
           Exit For
        End If
    Next A
    Print #1, "1.00"; "|"                                                                                                        '03-VERSÃO DO LAYOUT
    RI = RI + 1
    RI010 = RI010 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I012()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I012 ****************************************************************
    '****************************************************************************************************************************
     '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR SOMENTE PARA REL AUXILIAR *****************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I012 "
    LblMns.Caption = "REGISTRO I012": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I012"; "|";                                                                                                       '01-TIPO
    Print #1, "|";                                                                                                               '02-NUM.ORDERM DO INSTRUMENTO ASSOCIADO
    Print #1, "|";                                                                                                               '03-NATUREZA DO LIVRO
    Print #1, "0"; "|";                                                                                                          '04-0 DIGITAL 1-OUTROS
    Print #1, "|"                                                                                                                '05-HASH_AUZILIAR
    RI = RI + 1
    RI012 = RI012 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I015()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I015 ****************************************************************
    '****************************************************************************************************************************
     '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR SOMENTE PARA REL AUXILIAR *****************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I015 "
    LblMns.Caption = "REGISTRO I015": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I015"; "|";                                                                                                       '01-TIPO
    Print #1, "|"                                                                                                                '02-CODIGO CONTA AUXILIAR
    RI = RI + 1
    RI015 = RI015 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I020()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I020 ****************************************************************
    '****************************************************************************************************************************
    '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR *******************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
End Sub
Private Sub Registro_I030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I030 "
    LblMns.Caption = "REGISTRO I030": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivCadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I030"; "|";                                                                                                       '01-TIPO
    Print #1, "TERMO DE ABERTURA"; "|";                                                                                          '02-FIXO
    Print #1, Trim(TxtNumLiv); "|";                                                                                              '03-NUMERO DE ORDEM
    'Print #1, "1"; "|";                                                                                                         '03-NUMERO DE ORDEM
    Print #1, "LIVRO DIÁRIO"; "|";                                                                                               '04-NATUREZA DO LIVRO
    Print #1, "@@@@@"; "|";                                                                                                      '05-QUANTIDADE DE LINHA ARQUIVO DIGITAL
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '06-NOME EMPRESARIAL
    Print #1, TblConsLivEmpresa("JuntaComercial"); "|";                                                                          '07-JUNTA COMERCIALJUNTA COMERCIAL
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '08-CNPJCPF
    Print #1, Format(TblCons("DataNire"), "DDMMYYYY"); "|";                                                                      '09-DATA DO ARQUIVAMENTO DOS ATOS CONSTITUTIVOS.
    Print #1, Format(TblCons("UltDataNire"), "DDMMYYYY"); "|";                                                                   '10-DATA DO ARQUIVAMENTO CONVERSÃO DA SOCIEDADE
    Print #1, TblConsEmpresaCep("Nome") + "-" + TblConsEmpresaCep("UF"); "|"                                                     '11-MUNICIPIO
    Set TblCons = Nothing
    RI = RI + 1
    RI030 = RI030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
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
            If Len(TblCons_I050("Grupo")) = 6 Then ALoopIni = 4
            If Len(TblCons_I050("Grupo")) = 4 Then ALoopIni = 3
            If Len(TblCons_I050("Grupo")) = 3 Then ALoopIni = 2
            If Len(TblCons_I050("Grupo")) = 1 Then ALoopIni = 1
            For ALoop = ALoopIni To 1 Step -1
                SQL = " SELECT Natureza" + Chr(13)
                SQL = SQL + " FROM ContNatureza" + Chr(13)
                If ALoop = 1 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,1) = " + MSqlStr(Left(TblCons_I050("Grupo"), 1))
                If ALoop = 2 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,2) = " + MSqlStr(Left(TblCons_I050("Grupo"), 2))
                If ALoop = 3 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,4) = " + MSqlStr(Left(TblCons_I050("Grupo"), 4))
                If ALoop = 4 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,6) = " + MSqlStr(Left(TblCons_I050("Grupo"), 6))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then Exit For
            Next ALoop
            Natureza = TblCons("Natureza")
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
                    'Leiaute 1
                    'Print #1, "10"; "|";                                                                                        '02-CODIGO DA INSTITUIÇÃO
                    'Leiaute 2
                    Print #1, "20"; "|";                                                                                         '02-CODIGO DA INSTITUIÇÃO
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
                    Me.Caption = "Processando : REGISTRO I050                         CONTA : " + ClasSped
                    RI = RI + 1
                    RI051 = RI051 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '****************************************************************************************************************************
                End If
                Set TblCons_I051 = Nothing
                '****************************************************************************************************************************
                '********************************************* REGISTRO I052 ****************************************************************
                '****************************************************************************************************************************
                Print #1, "|";
                Print #1, "I052"; "|";                                                                                           '01-TIPO
                Print #1, "|";                                                                                                   '02-CCUSTO CONCENTRADOR
                If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, Left(TblCons_I050("Grupo"), 6); "|"                    '03-AGLUTINADOR DE BALANÇO
                If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, Left(TblCons_I050("Grupo"), 4); "|"
                If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, Left(TblCons_I050("Grupo"), 2); "|"
                If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, Left(TblCons_I050("Grupo"), 1); "|"
                If Len(TblCons_I050("Classificacao")) = 1 Then Print #1, "|";
                RI = RI + 1
                RI052 = RI052 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
            '****************************************************************************************************************************
            TblCons_I050.MoveNext
        Wend
    End If
    Set TblCons_I050 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    DoEvents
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
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I100()
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub    ' NÃO GERAR
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '********************************************* REGISTRO I100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I100"
    LblMns.Caption = "REGISTRO I100 - CCustos": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_CCUSTOTMP"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_CCUSTOTMP AS" + Chr(13)
    SQL = SQL + " SELECT DISTINCT C.CCusto AS codigo FROM  ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + " WHERE (empresa,registro) IN (SELECT empresa,registro" + Chr(13)
    SQL = SQL + "                               FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                               WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                               AND    Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + "                              )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadCCusto" + Chr(13)
    SQL = SQL + "  WHERE Codigo IN (SELECT Codigo FROM  " + "T" + UsuarioCodigo + "_CCUSTOTMP)" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_I100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I100.EOF) Then
        TblCons_I100.MoveFirst
        While Not (TblCons_I100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "I100"; "|";                                                                                               '01-TIPO
            Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                       '02-DATA INCLUSÃO
            Print #1, TblCons_I100("Codigo"); "|";                                                                               '03-CODIGO
            Print #1, TblCons_I100("Nome"); "|"                                                                                  '04-DESCRICAO
            RI = RI + 1
            RI100 = RI100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons_I100.MoveNext
        Wend
    End If
    Set TblCons_I100 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 10
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I150 ****************************************************************
    '****************************************************************************************************************************
    MesBase = TxtDataInicio
    While (MesBase <> MDataPrx(TxtDataTermino))
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I150 "
        LblMns.Caption = "REGISTRO I150 - Saldos Mes :" + MesBase: DoEvents
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "I150"; "|";                                                                                                       '01-TIPO
        Print #1, Format(MDataPri(MesBase), "DDMMYYYY"); "|";                                                                               '02-DATA INICIO
        Print #1, Format(MDataUlt(MesBase), "DDMMYYYY"); "|"                                                                               '03-DATA TERMINO
        RI = RI + 1
        RI150 = RI150 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '************************************************************************************************************************
        '***************************************** REGISTRO I155 ****************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I155"
        LblMns.Caption = "REGISTRO I155 - Saldos Mes :" + MesBase: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT * FROM ContplanoSaldo" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   Redutor<>'00000-0'" + Chr(13)
        SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
        SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) <> 0" + Chr(13)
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
                TblCons_I155.MoveNext
            Wend
        End If
        Set TblCons_I155 = Nothing
        '************************************************************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************************************************************
    Wend
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 30
    DoEvents
    '****************************************************************************************************************************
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
                        If Not IsNull(TblCons_I250("Historico")) Then
                            Print #1, MChrDos(TblCons_I250("Historico")); "|";                                                      '08-HISTORICO
                        Else
                            Print #1, MChrDos("NOSSO LANCAMENTO"); "|";
                        End If
                        Print #1, "|"                                                                                               '09-COD.PARTIDA
                        RI = RI + 1
                        RI250 = RI250 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    '************************************************************************************************************
                    If TblCons_I250("Credite") <> "00000000000-0" Then
                        Print #1, "|";
                        Print #1, "I250"; "|";                                                                                      '01-TIPO
                        Print #1, TblCons_I250("Credite"); "|";                                                                     '02-CLASSIFICACAO
                        Print #1, "|";                                                                                              '03-CCUSTO
                        Print #1, Trim(PFormat(TblCons_I250("Valor"), "9999999999#,##")); "|";                                      '04-VALOR
                        Print #1, "C"; "|";                                                                                         '05-D/C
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
                        If Not IsNull(TblCons_I250("Historico")) Then
                            Print #1, Left(MChrDos(TblCons_I250("Historico")), 130); "|";                                           '08-HISTORICO
                        Else
                            Print #1, Left(MChrDos("NOSSO LANCAMENTO"), 130); "|";                                                  '08-HISTORICO
                        End If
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
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I300()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I300 ****************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR *******************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
    Me.Caption = "Processando : REGISTRO I300 "
    LblMns.Caption = "SALDOS C.CUSTO": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Data " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " GROUP BY Data" + Chr(13)
    SQL = SQL + " ORDER BY Data"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '********************************************************************************************************************
    Set TblCons_I300 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I300.EOF) Then
        TblCons_I300.MoveFirst
        While Not (TblCons_I300.EOF)
            '********************************************************************************************************************
            LblMns.Caption = "SALDOS C.CUSTO - " + Format(TblCons_I300("Data"), "DDMMYYYY"): DoEvents: DoEvents
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "I300"; "|";                                                                                               '01-TIPO
            Print #1, Format(TblCons_I300("Data"), "DDMMYYYY"); "|"                                                              '02-DATA BALANCETE
            RI = RI + 1
            RI300 = RI300 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT * FROM " + Chr(13)
            SQL = SQL + "(" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao,'D' AS DC FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Debite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I300("Data")) + Chr(13)
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao,'C' AS DC FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I300("Data")) + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " ORDER BY Classificacao,DC DESC"
            '********************************************************************************************************************
            Set TblCons_I310 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I310.EOF) Then
                TblCons_I310.MoveFirst
                While Not (TblCons_I310.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT CCusto,SUM(TotalDebito) AS TotalDebito,SUM(TotalCredito) AS TotalCredito FROM" + Chr(13)
                    SQL = SQL + " (" + Chr(13)
                    SQL = SQL + "   SELECT CCusto,SUM(Valor) AS TotalDebito,0 AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamentoCCusto" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_I300("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Debite = " + MSqlStr(Mid(TblCons_I310("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + "   AND   DC = " + MSqlStr("D") + Chr(13)
                    SQL = SQL + "   GROUP BY CCusto" + Chr(13)
                    SQL = SQL + "   UNION ALL" + Chr(13)
                    SQL = SQL + "   SELECT  CCusto,0 AS TotalDebito,SUM(Valor) AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamentoCCusto" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_I300("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Credite = " + MSqlStr(Mid(TblCons_I310("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + "   AND   DC = " + MSqlStr("C") + Chr(13)
                    SQL = SQL + "   GROUP BY CCusto" + Chr(13)
                    SQL = SQL + " )" + Chr(13)
                    SQL = SQL + " GROUP BY CCusto"
                    '*************************************************************************************************************
                    Set TblCons_I310Tot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons_I310Tot.EOF) Then
                        TblCons_I310Tot.MoveFirst
                        While Not (TblCons_I310Tot.EOF)
                            Print #1, "|";
                            Print #1, "I310"; "|";                                                                                    '01-TIPO
                            Print #1, TblCons_I310("Classificacao"); "|";                                                             '02-CLASSIFICACAO
                            Print #1, "|";                                                                                            '03-CCUSTO
                            Print #1, Trim(PFormat(TblCons_I310Tot("TotalDebito"), "9999999999#,##")); "|";                           '04-TOTALDEBITO
                            Print #1, Trim(PFormat(TblCons_I310Tot("TotalCredito"), "9999999999#,##")); "|"                           '04-TOTALCREDITO
                            '******************************************************************************************************
                            RI = RI + 1
                            RI310 = RI310 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '******************************************************************************************************
                            TblCons_I310Tot.MoveNext
                            '******************************************************************************************************
                        Wend
                    End If
                    Set TblCons_I310Tot = Nothing
                    TblCons_I310.MoveNext
                Wend
            End If
            Set TblCons_I310 = Nothing
            TblCons_I300.MoveNext
        Wend
    End If
    Set TblCons_I300 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    DoEvents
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
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I500 ****************************************************************
    '****************************************************************************************************************************
    '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR SOMENTE PARA REL AUXILIAR *****************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I500 "
    LblMns.Caption = "RAZAO AUXILIAR": DoEvents
    '****************************************************************************************************************************
    LblMns.Caption = "FONTES"
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I500"; "|";                                                                                               '01-TIPO
    Print #1, "10"; "|"                                                                                                  '02-TAMANHO FONTES
    RI = RI + 1
    RI500 = RI500 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "I510"; "|";                                                                                               '01-TIPO
    Print #1, "10"; "|"                                                                                                  '02-NOME
    Print #1, "10"; "|"                                                                                                  '03-NOME
    Print #1, "10"; "|"                                                                                                  '04-NOME
    Print #1, "10"; "|"                                                                                                  '05-NOME
    Print #1, "10"; "|"                                                                                                  '06-NOME
    Print #1, "10"; "|"                                                                                                  '07-NOME
    RI = RI + 1
    RI500 = RI500 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '|I510|COD_PROD|COD_PRODUTO|C|13||15|
    '|I510|DSC_PROD|DESCRIÇÃO|C|18||20|
    '|I510|QTD_PROD|QUANTIDADE|N|13|2|15|
    '|I510|VR_UNIT|VR_UNITARIO|N|13|3|15|
    '|I510|VR_TOT|VALOR_TOTAL|N|13|2|15|
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I550()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I550 ****************************************************************
    '****************************************************************************************************************************
    '
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR SOMENTE PARA REL AUXILIAR *****************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    Exit Sub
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
Private Sub Registro_J005()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J005 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J005"; "|";                                                                                                       '01-TIPO
    Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                               '02-DATA INICIO
    Print #1, Format(DataTermino, "DDMMYYYY"); "|";                                                                              '03-DATA TERMINO
    Print #1, "1"; "|";                                                                                                          '04-1 DEMOSNTRAÇÃO CONTÁBEIS
    Print #1, "|"                                                                                                                '05-CABEÇALHO DA DEMONSTRAÇÃO
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ005 = RJ005 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J100"
    LblMns.Caption = "REGISTRO J100 - Contas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Elementar" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND   Classificacao <= " + MSqlStr("29999999999-9") + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_J100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_J100.EOF) Then
        TblCons_J100.MoveFirst
        While Not (TblCons_J100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "J100"; "|";                                                                                               '01-TIPO
            If Len(TblCons_J100("Classificacao")) = 6 Then Grupo = Left(TblCons_J100("Grupo"), 6): Print #1, Grupo; "|";
            If Len(TblCons_J100("Classificacao")) = 4 Then Grupo = Left(TblCons_J100("Grupo"), 4): Print #1, Grupo; "|";
            If Len(TblCons_J100("Classificacao")) = 2 Then Grupo = Left(TblCons_J100("Grupo"), 2): Print #1, Grupo; "|";
            If Len(TblCons_J100("Classificacao")) = 1 Then Grupo = Left(TblCons_J100("Grupo"), 1): Print #1, Grupo; "|";
            If Len(TblCons_J100("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '03-Nivel
            If Len(TblCons_J100("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_J100("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_J100("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_J100("Classificacao")) = 1 Then Print #1, "1"; "|";
            If Left(TblCons_J100("Classificacao"), 1) = "1" Then
               Print #1, "1"; "|";                                                                                               '04-1 ATIVO   2 PASSIVO
            Else
               Print #1, "2"; "|";
            End If
            Print #1, TblCons_J100("Descricao"); "|";                                                                            '05-DESCRICAO
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
            SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            SaldoFinal = TblCons("SaldoFinal")
            Set TblCons = Nothing
            '********************************************************************************************************************
            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                      '06-VALOR
            Print #1, MDC(IIf(IsNull(SaldoFinal), 0, SaldoFinal)); "|"                                                                                      '07-D/C
            '********************************************************************************************************************
            RJ = RJ + 1
            RJ100 = RJ100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons_J100.MoveNext
        Wend
    End If
    Set TblCons_J100 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J150 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J150"
    LblMns.Caption = "REGISTRO J150 - Conta Resultado": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa,Redutor,Debito,Credito,Classificacao,SaldoFinal" + Chr(13)
    SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IxContPlanoSaldo_SpedDb ON " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped (Debito) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IxContPlanoSaldo_SpedCr ON " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped (Credito) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IxContPlanoSaldo_SpedCl ON " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Debite," + Chr(13)
    SQL = SQL + " Credite," + Chr(13)
    SQL = SQL + " Valor" + Chr(13)
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*******************************************************************************************************************
            SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Debite"))
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Credite"))
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            Set TblConsAp = Nothing
            '*******************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Elementar," + Chr(13)
    SQL = SQL + " IndSit" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND   Classificacao > " + MSqlStr("29999999999-9") + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_J150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_J150.EOF) Then
        TblCons_J150.MoveFirst
        While Not (TblCons_J150.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "J150"; "|";                                                                                               '01-TIPO
            If Len(TblCons_J150("Classificacao")) = 6 Then Grupo = Left(TblCons_J150("Grupo"), 6): Print #1, Grupo; "|";         '02-COD.AGLUTINACAO
            If Len(TblCons_J150("Classificacao")) = 4 Then Grupo = Left(TblCons_J150("Grupo"), 4): Print #1, Grupo; "|";
            If Len(TblCons_J150("Classificacao")) = 2 Then Grupo = Left(TblCons_J150("Grupo"), 2): Print #1, Grupo; "|";
            If Len(TblCons_J150("Classificacao")) = 1 Then Grupo = Left(TblCons_J150("Grupo"), 1): Print #1, Grupo; "|";
            '********************************************************************************************************************
            If Len(TblCons_J150("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '03-Nivel
            If Len(TblCons_J150("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_J150("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_J150("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_J150("Classificacao")) = 1 Then Print #1, "1"; "|";
            Print #1, TblCons_J150("Descricao"); "|";                                                                            '04-DESCRICAO
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
            SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            SaldoFinal = MVal(TblCons("SaldoFinal"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                      '05-VALOR
            '********************************************************************************************************************
            If SaldoFinal < 0 Then Print #1, "N"; "|"                                                                             '06-IND.SITUACAÇÃO
            If SaldoFinal >= 0 Then Print #1, "P"; "|"
            'Print #1, TblCons_J150("IndSit"); "|"
            '********************************************************************************************************************
            SaldoFinal = 0
            '********************************************************************************************************************
            RJ = RJ + 1
            RJ150 = RJ150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons_J150.MoveNext
        Wend
    End If
    Set TblCons_J150 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J800()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J800 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J800"; "|";                                                                                                       '01-TIPO
    Print #1, "OBSERVAÇÕES DO DEM.CTA.RESULTADO"; "|";                                                                           '02-OBSERVAÇÕES DO DEM.CTA.RESULTADO
    Print #1, "J800FIM"; "|"                                                                                                     '03-FIXO ENCERRAMENTO
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ800 = RJ800 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J900()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J900 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J900"; "|";                                                                                                       '01-TIPO
    Print #1, "TERMO DE ENCERRAMENTO"; "|";                                                                                      '02-FIXO
    'Print #1, "1"; "|";                                                                                                         '03-NUM.ORDEM
    Print #1, Trim(TxtNumLiv); "|";                                                                                              '03-NUMERO DE ORDEM
    Print #1, "LIVRO DIÁRIO"; "|";                                                                                               '04-NAT.LIVRO
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '05-NOME
    Print #1, "@@@@@"; "|";                                                                                                      '06-QUANTIDADE DE LINHA ARQUIVO DIGITAL
    Print #1, Replace(DataInicio, "/", ""); "|";                                                                                 '07-INICIO
    Print #1, Replace(DataTermino, "/", ""); "|"                                                                                 '08-TERMINO
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ900 = RJ900 + 1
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
    Print #1, "DIRETOR"; "|";                                                                                                    '04-QUALIFICACAO
    '*************Alteração Renato 14/07/2011******************************************************
    'Print #1, "203"; "|";                                                                                                       '05-QUALIFICACAOCOD
    Print #1, MTrim(TxtQualifCodDiretor); "|";                                                                                          '05-QUALIFICACAOCOD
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
    If R0001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0007 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0007"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0007, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0020 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0020"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0020, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0990, "99999999999999")); "|"                                                                    'TOTAL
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
    '****************************************************************************************************************************
    If RI010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI012 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I012"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI012, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI015 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I015"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI015, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI020 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I020"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI020, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I030"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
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
    If RI052 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I052"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI052, "99999999999999")); "|"                                                                    'TOTAL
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
     If RI100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI100, "99999999999999")); "|"                                                                    'TOTAL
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
    If RI300 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I300"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI300, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI310 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I310"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI300, "99999999999999")); "|"                                                                    'TOTAL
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
    If RI500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RI510 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I510"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI510, "99999999999999")); "|"                                                                    'TOTAL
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
    If RJ005 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J005"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ005, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J150"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ800 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J800"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ800, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ900 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J900"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ900, "99999999999999")); "|"                                                                    'TOTAL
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
    If Linha = 120914 Then
        A = A
    End If
    If Linha = LinhaAnalise Then MsgBox "Linha:" + CStr(Linha), vbExclamation, "Atenção"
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


