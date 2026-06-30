VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivSintegra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sintegra"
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
   Icon            =   "FrmLivSintegra.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.OptionButton OptNormal 
      Caption         =   "Normal"
      Height          =   255
      Left            =   4250
      TabIndex        =   56
      Top             =   4150
      Value           =   -1  'True
      Width           =   1260
   End
   Begin VB.OptionButton OptRetAdi 
      Caption         =   "Retificação aditiva"
      Height          =   255
      Left            =   7400
      TabIndex        =   55
      Top             =   4150
      Width           =   1700
   End
   Begin VB.OptionButton OptRetTot 
      Caption         =   "Retificação total"
      Height          =   255
      Left            =   5500
      TabIndex        =   54
      Top             =   4150
      Width           =   1500
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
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
      Begin VBUProgressBarControl.VBUProgress Termometro2 
         Height          =   165
         Left            =   4110
         Top             =   5400
         Visible         =   0   'False
         Width           =   4920
         _ExtentX        =   8678
         _ExtentY        =   291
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
         Picture         =   "FrmLivSintegra.frx":08CA
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.CheckBox ChkSat 
         Caption         =   "Gerar Sat/Nfce (Não valida no PVA)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   210
         Left            =   360
         TabIndex        =   25
         Top             =   5300
         Width           =   3285
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8880
         TabIndex        =   57
         Top             =   5790
         Width           =   385
      End
      Begin VB.Frame Frame5 
         Height          =   5000
         Left            =   360
         TabIndex        =   1
         Top             =   200
         Width           =   3405
         Begin VB.CheckBox ChkArq 
            Caption         =   "61R - Registro Mensal de Mercadorias"
            Enabled         =   0   'False
            Height          =   210
            Index           =   65
            Left            =   45
            TabIndex        =   15
            Top             =   2820
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "10 - Mestre do Estabelecimento"
            ForeColor       =   &H000000FF&
            Height          =   210
            Index           =   10
            Left            =   45
            TabIndex        =   2
            Top             =   150
            Value           =   1  'Checked
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "11 - Dados Complementares Informante"
            ForeColor       =   &H000000FF&
            Height          =   210
            Index           =   11
            Left            =   50
            TabIndex        =   3
            Top             =   350
            Value           =   1  'Checked
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "50 - Notas Fiscais - ICMS"
            Height          =   210
            Index           =   50
            Left            =   50
            TabIndex        =   4
            Top             =   550
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "51 - Notas Fiscais - IPI (Indústria)"
            Enabled         =   0   'False
            Height          =   210
            Index           =   51
            Left            =   50
            TabIndex        =   5
            Top             =   750
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "53 - Notas Fiscais - Substituição Trib."
            Enabled         =   0   'False
            Height          =   210
            Index           =   53
            Left            =   50
            TabIndex        =   6
            Top             =   950
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "54 - Movimentação de Produtos"
            Enabled         =   0   'False
            Height          =   210
            Index           =   54
            Left            =   50
            TabIndex        =   7
            Top             =   1150
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "55 - Gia Nacional Rec.e Tributos Est."
            ForeColor       =   &H00808080&
            Height          =   210
            Index           =   55
            Left            =   50
            TabIndex        =   8
            Top             =   1350
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "56 - Operações Veiculos Novos"
            ForeColor       =   &H00808080&
            Height          =   210
            Index           =   56
            Left            =   50
            TabIndex        =   9
            Top             =   1550
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "60 - Cupom Fiscal e ECFs"
            Height          =   210
            Index           =   60
            Left            =   50
            TabIndex        =   10
            Top             =   1750
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "61 - Mod_04/Mod_13/Mod_15/Mod_65"
            Height          =   210
            Index           =   61
            Left            =   45
            TabIndex        =   14
            Top             =   2625
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "70 - Notas Fiscais - Transportes - CT"
            Height          =   210
            Index           =   70
            Left            =   45
            TabIndex        =   16
            Top             =   3015
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "71 - Movimentação de Cargas - CT"
            ForeColor       =   &H00808080&
            Height          =   210
            Index           =   71
            Left            =   45
            TabIndex        =   17
            Top             =   3225
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "74 - Registro de Inventario - Modelo 7"
            ForeColor       =   &H00FF0000&
            Height          =   210
            Index           =   74
            Left            =   45
            TabIndex        =   18
            Top             =   3420
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "75 - Cadastro de Produtos e Serviços"
            Height          =   210
            Index           =   75
            Left            =   45
            TabIndex        =   19
            Top             =   3615
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "76 - Notas Fiscais - Comunicações - PS"
            ForeColor       =   &H00808080&
            Height          =   210
            Index           =   76
            Left            =   45
            TabIndex        =   20
            Top             =   3825
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "77 - Movimentação da NF Comunic-PS"
            ForeColor       =   &H00808080&
            Height          =   210
            Index           =   77
            Left            =   45
            TabIndex        =   21
            Top             =   4020
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "90 - Totalizador e Fechamento Arquivo"
            ForeColor       =   &H000000FF&
            Height          =   210
            Index           =   90
            Left            =   45
            TabIndex        =   24
            Top             =   4620
            Value           =   1  'Checked
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "86 - Complemento de Exportação"
            Height          =   210
            Index           =   86
            Left            =   45
            TabIndex        =   23
            Top             =   4425
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "85 - Informações de Exportação"
            Height          =   210
            Index           =   85
            Left            =   45
            TabIndex        =   22
            Top             =   4230
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "60D - Resumo Diário Mercadorias"
            Enabled         =   0   'False
            Height          =   210
            Index           =   62
            Left            =   45
            TabIndex        =   11
            Top             =   1965
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "60I - Item do Cupom Fiscal"
            Enabled         =   0   'False
            Height          =   210
            Index           =   63
            Left            =   45
            TabIndex        =   12
            Top             =   2175
            Width           =   3200
         End
         Begin VB.CheckBox ChkArq 
            Caption         =   "60R - Registro Mensal de Mercadorias"
            Enabled         =   0   'False
            Height          =   210
            Index           =   64
            Left            =   45
            TabIndex        =   13
            Top             =   2400
            Width           =   3200
         End
      End
      Begin VB.TextBox TxtInv 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9900
         MaxLength       =   10
         TabIndex        =   50
         Top             =   5250
         Width           =   1200
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   315
         Left            =   4110
         Top             =   5250
         Width           =   4920
         _ExtentX        =   8678
         _ExtentY        =   556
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
         Picture         =   "FrmLivSintegra.frx":08E6
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.OptionButton OptEntrada 
         Caption         =   "Entradas"
         Height          =   200
         Left            =   960
         TabIndex        =   45
         Top             =   5955
         Width           =   945
      End
      Begin VB.OptionButton OptSaida 
         Caption         =   "Saídas"
         Height          =   200
         Left            =   975
         TabIndex        =   44
         Top             =   5685
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   285
         Left            =   4125
         TabIndex        =   48
         Top             =   5805
         Width           =   4650
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4100
         TabIndex        =   26
         Top             =   200
         Width           =   7035
         Begin VB.TextBox TxtRegEcfFinal 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5760
            MaxLength       =   10
            TabIndex        =   42
            Top             =   4650
            Width           =   1200
         End
         Begin VB.TextBox TxtRegEcfInicial 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4350
            MaxLength       =   10
            TabIndex        =   40
            Top             =   4650
            Width           =   1200
         End
         Begin VB.ListBox ListaUf 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1500
            Left            =   5940
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   2130
            Width           =   1005
         End
         Begin VB.TextBox TxtRegInicial 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4350
            MaxLength       =   16
            TabIndex        =   36
            Top             =   4300
            Width           =   1200
         End
         Begin VB.TextBox TxtRegFinal 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5760
            MaxLength       =   16
            TabIndex        =   38
            Top             =   4300
            Width           =   1200
         End
         Begin VB.TextBox TxtFinal 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2300
            MaxLength       =   10
            TabIndex        =   34
            Top             =   4300
            Width           =   1200
         End
         Begin VB.TextBox TxtInicial 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   720
            MaxLength       =   10
            TabIndex        =   32
            Top             =   4320
            Width           =   1200
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   1500
            Left            =   105
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   28
            Top             =   2130
            Width           =   5700
         End
         Begin VB.Label LblSintegra 
            Alignment       =   2  'Center
            Caption         =   "SINTEGRA-1608A"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   20.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H001A8CD0&
            Height          =   435
            Left            =   2160
            TabIndex        =   58
            Top             =   210
            Width           =   4575
         End
         Begin VB.Label Label8 
            Caption         =   "Finalidade do Arquivo:"
            Height          =   255
            Left            =   120
            TabIndex        =   53
            Top             =   3720
            Width           =   2055
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            Caption         =   " Sistema Integrado de Informações Sobre Operações Interestaduais com Mercadoria e Serviços"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   2280
            TabIndex        =   52
            Top             =   720
            Width           =   4275
         End
         Begin VB.Image Image1 
            Height          =   1575
            Left            =   100
            Picture         =   "FrmLivSintegra.frx":0902
            Stretch         =   -1  'True
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label LblRegEcfA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   5610
            TabIndex        =   41
            Top             =   4650
            Width           =   120
         End
         Begin VB.Label LblRegEcf 
            AutoSize        =   -1  'True
            Caption         =   "&Reg.Ecf:"
            Height          =   210
            Left            =   3630
            TabIndex        =   39
            Top             =   4650
            Width           =   615
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "UFs"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   5940
            TabIndex        =   29
            Top             =   1875
            Width           =   1005
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Registro:"
            Height          =   210
            Left            =   3630
            TabIndex        =   35
            Top             =   4305
            Width           =   645
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   5610
            TabIndex        =   37
            Top             =   4305
            Width           =   120
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2055
            TabIndex        =   33
            Top             =   4305
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo:"
            Height          =   210
            Left            =   90
            TabIndex        =   31
            Top             =   4320
            Width           =   585
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   27
            Top             =   1875
            Width           =   5700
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
         Left            =   9375
         TabIndex        =   49
         ToolTipText     =   "Sair"
         Top             =   5595
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivSintegra.frx":1543
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   360
         TabIndex        =   43
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5625
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivSintegra.frx":185D
      End
      Begin Threed.SSCommand CmdAgrupar 
         Height          =   600
         Left            =   2100
         TabIndex        =   46
         ToolTipText     =   "Agrupar os Arquivos de Entradas e Saídas"
         Top             =   5625
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "&Agrupar"
         Outline         =   0   'False
         Picture         =   "FrmLivSintegra.frx":1B77
      End
      Begin VB.Label LblInv 
         AutoSize        =   -1  'True
         Caption         =   "&Invent.:"
         Height          =   210
         Left            =   9240
         TabIndex        =   51
         Top             =   5250
         Width           =   525
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo"
         Height          =   210
         Left            =   4095
         TabIndex        =   47
         Top             =   5595
         Width           =   1455
      End
   End
End
Attribute VB_Name = "FrmLivSintegra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim CnpjEmp As String
Dim CnpjEmpComp As String
Dim Sort As String
Dim TblConsEmpresa As Recordset
Dim TblConsEmpresaCep As Recordset
Dim TblConsLivEmpresa As Recordset
Dim Titulo As String
Dim SUBSTRibut As Boolean
'********************************************************************************************************************************
Dim RegApur As Integer
Dim RegApurAliq As Single
'********************************************************************************************************************************
Dim Seq50 As Single
Dim Seq51 As Single
Dim Seq53 As Single
Dim Seq54 As Single
Dim Seq60 As Single

Dim Seq61 As Single
Dim Seq65 As Single

Dim Seq70 As Single
Dim Seq74 As Single
Dim Seq75 As Single
Dim Seq85 As Single
Dim Seq86 As Single
Dim Seq90 As Single
'*********************************************************************************************************************************
Dim TblConsVendaEcf As Recordset
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    '****************************************************************************************************************************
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
    LblRegEcf.Visible = False
    LblRegEcfA.Visible = False
    TxtRegEcfInicial.Visible = False
    TxtRegEcfFinal.Visible = False
    TxtRegEcfInicial = EE + "000001"
    TxtRegEcfFinal = EE + "999999"
    ChkArq(60).Value = 0
    '****************************************************************************************************************************
    'LblTipo.Caption = TipoOracle
    If TipoOracle = "INDUSTRIA" Then
        ChkArq(51).Enabled = True
    Else
        ChkArq(51).Enabled = False
    End If
    ChkArq(55).Enabled = False
    ChkArq(56).Enabled = False
    
    ChkArq(61).Enabled = False
    ChkArq(65).Enabled = False
    
    ChkArq(71).Enabled = False
    ChkArq(76).Enabled = False
    ChkArq(77).Enabled = False
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Sintegra")) Then
        MkDir "F:\Sintegra"
    End If
    TxtArquivo = UCase("F:\Sintegra\Sintegra" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("Sintegra" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Util\Sort64.exe")) Then
        MsgBox "Geração não autorizada. " + Chr(13) + "No caminho F:\Util, não foi encontrado o arquivo Sort64.exe." + Chr(13) + "Revise a instalação e tente novamente.", vbExclamation, "Atenção !!!"
        CmdImpOk.Enabled = False
        CmdAgrupar.Enabled = False
    Else
        CmdImpOk.Enabled = True
        CmdAgrupar.Enabled = True
    End If
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
           Exit For
        End If
    Next A
    '****************************************************************************************************************************
    SQL = " SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmp = Left(PFormat(TblCons(0), "{##############}"), 7)
    CnpjEmpComp = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    ListaUf.AddItem ("AC")
    ListaUf.AddItem ("AL")
    ListaUf.AddItem ("AP")
    ListaUf.AddItem ("AM")
    ListaUf.AddItem ("BA")
    ListaUf.AddItem ("CE")
    ListaUf.AddItem ("DF")
    ListaUf.AddItem ("ES")
    ListaUf.AddItem ("GO")
    ListaUf.AddItem ("MA")
    ListaUf.AddItem ("MT")
    ListaUf.AddItem ("MS")
    ListaUf.AddItem ("MG")
    ListaUf.AddItem ("PA")
    ListaUf.AddItem ("PB")
    ListaUf.AddItem ("PR")
    ListaUf.AddItem ("PE")
    ListaUf.AddItem ("PI")
    ListaUf.AddItem ("RN")
    ListaUf.AddItem ("RS")
    ListaUf.AddItem ("RJ")
    ListaUf.AddItem ("RO")
    ListaUf.AddItem ("RR")
    ListaUf.AddItem ("SC")
    ListaUf.AddItem ("SE")
    ListaUf.AddItem ("SP")
    ListaUf.AddItem ("TO")
    ListaUf.AddItem ("FN")
    ListaUf.AddItem ("EX")
    ListaUf.AddItem ("IM")
    '****************************************************************************************************************************
    For A = 0 To ListaUf.ListCount - 1
           ListaUf.Selected(A) = True
    Next A
    '****************************************************************************************************************************
    Arq = PastaLinner + "ARQUIVO.010": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.011": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.050": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.051": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.053": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.054": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.060": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.061": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.065": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.070": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.074": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.075": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.085": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.086": If ArquivExiste(Arq) Then Kill Arq
    Arq = PastaLinner + "ARQUIVO.090": If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    Exit Sub
1000
    Close
    Kill Arq
    Unload Me
End Sub
'#215306 - Sintegra - Não mandar no totalizador quando não houver registro 50 - Gerar HotFix
Private Sub ChkArq_Click(Index As Integer)
    Dim i As Integer
    If Index = 50 Then
        If ChkArq(50).Value = 0 Then
           ChkArq(51).Value = vbUnchecked: ChkArq(51).Enabled = False
           ChkArq(53).Value = vbUnchecked: ChkArq(53).Enabled = False
           ChkArq(54).Value = vbUnchecked: ChkArq(54).Enabled = False
        Else
           ChkArq(51).Enabled = True
           ChkArq(53).Enabled = True
           ChkArq(54).Enabled = True
        End If
    End If
    
    
    
    
    If Index = 60 Then
        If ChkArq(60).Value = 0 Then
            LblRegEcf.Visible = False
            LblRegEcfA.Visible = False
            TxtRegEcfInicial.Visible = False
            TxtRegEcfFinal.Visible = False
            For i = 61 To 65
                ChkArq(i).Value = vbUnchecked
                ChkArq(i).Enabled = False
            Next
        Else
            LblRegEcf.Visible = True
            LblRegEcfA.Visible = True
            TxtRegEcfInicial.Visible = True
            TxtRegEcfFinal.Visible = True
            For i = 61 To 65
                ChkArq(i).Enabled = True
            Next
        End If
    End If
    
    Select Case Index
        Case 54, 62, 63, 64
            If ChkArq(54).Value = vbChecked Or ChkArq(62).Value = vbChecked Or ChkArq(63).Value = vbChecked Or ChkArq(64).Value = vbChecked Then
                ChkArq(75).Value = vbChecked
            Else
                ChkArq(75).Value = vbUnchecked
            End If
    End Select
    
    If Index = 74 Then
        If ChkArq(74).Value = 0 Then
            LblInv.Visible = False
            TxtInv.Visible = False
        Else
            LblInv.Visible = True
            TxtInv.Visible = True
        End If
    End If
    
    If Index = 75 Then
        If ChkArq(75).Value = vbUnchecked And (ChkArq(54).Value = vbChecked Or ChkArq(62).Value = vbChecked Or ChkArq(63).Value = vbChecked Or ChkArq(64).Value = vbChecked) Then
            LblInv.Visible = False
            TxtInv.Visible = False
        Else
            LblInv.Visible = True
            TxtInv.Visible = True
        End If
    End If
End Sub
Private Sub OptEntrada_Click()
    ChkArq(60).Enabled = False
    ChkArq(60).Value = 0
    ChkArq(74).Enabled = False
    ChkArq(74).Value = 0
    TxtRegInicial = TblWorkEmp("Empresa") + "000000000001"
    TxtRegFinal = TblWorkEmp("Empresa") + "000000999999"
End Sub
Private Sub OptSaida_Click()
    ChkArq(60).Enabled = True
    ChkArq(60).Value = 0
    ChkArq(74).Enabled = True
    ChkArq(74).Value = 0
    TxtRegInicial = TblWorkEmp("Empresa") + "000001"
    TxtRegFinal = TblWorkEmp("Empresa") + "999999"
End Sub
Private Sub TxtInv_GotFocus()
    If TxtInv = "" Then TxtInv = "31/12/2010"
    TxtInv.SelStart = 0
    TxtInv.SelLength = Len(TxtInv)
    TxtInv.BackColor = &H80000016
End Sub
Private Sub TxtInv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtInv_LostFocus()
    TxtInv.BackColor = &H80000005
    If Len(TxtInv) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtInv: Mascara: TxtInv = MascRet
    End If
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
Private Sub TxtRegInicial_GotFocus()
    TxtRegInicial.SelStart = 0
    TxtRegInicial.SelLength = Len(TxtRegInicial)
    TxtRegInicial.BackColor = &H80000016
End Sub
Private Sub TxtRegInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegInicial_LostFocus()
    TxtRegInicial.BackColor = &H80000005
    If Len(TxtRegInicial) <> 0 Then
        MascTip = "########": MascCpo = TxtRegInicial: Mascara: TxtRegInicial = MascRet
    End If
End Sub
Private Sub TxtRegFinal_GotFocus()
    TxtRegFinal.SelStart = 0
    TxtRegFinal.SelLength = Len(TxtRegFinal)
    TxtRegFinal.BackColor = &H80000016
End Sub
Private Sub TxtRegFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegFinal_LostFocus()
    TxtRegFinal.BackColor = &H80000005
    If Len(TxtRegFinal) <> 0 Then
        MascTip = "########": MascCpo = TxtRegFinal: Mascara: TxtRegFinal = MascRet
    End If
End Sub
Private Sub TxtRegEcfInicial_GotFocus()
    TxtRegEcfInicial.SelStart = 0
    TxtRegEcfInicial.SelLength = Len(TxtRegEcfInicial)
    TxtRegEcfInicial.BackColor = &H80000016
End Sub
Private Sub TxtRegEcfInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegEcfInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegEcfInicial_LostFocus()
    TxtRegEcfInicial.BackColor = &H80000005
    If Len(TxtRegEcfInicial) <> 0 Then
        MascTip = "########": MascCpo = TxtRegEcfInicial: Mascara: TxtRegEcfInicial = MascRet
    End If
End Sub
Private Sub TxtRegEcfFinal_GotFocus()
    TxtRegEcfFinal.SelStart = 0
    TxtRegEcfFinal.SelLength = Len(TxtRegEcfFinal)
    TxtRegEcfFinal.BackColor = &H80000016
End Sub
Private Sub TxtRegEcfFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegEcfFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegEcfFinal_LostFocus()
    TxtRegEcfFinal.BackColor = &H80000005
    If Len(TxtRegEcfFinal) <> 0 Then
        MascTip = "########": MascCpo = TxtRegEcfFinal: Mascara: TxtRegEcfFinal = MascRet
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
Private Sub ListaEmpresa_Click()
    MinMaxReg
End Sub
Private Sub MinMaxReg()
    If PLstCount(ListaEmpresa) = 0 Then
        TxtRegInicial = ""
        TxtRegFinal = ""
        '************************************************************************************************************************
        TxtRegEcfInicial = ""
        TxtRegEcfFinal = ""
        Exit Sub
    End If
    '****************************************************************************************************************************
    EI = "99"
    EF = "00"
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
           If Left(ListaEmpresa.List(A), 2) < EI Then EI = Left(ListaEmpresa.List(A), 2)
           If Left(ListaEmpresa.List(A), 2) <> EF Then EF = Left(ListaEmpresa.List(A), 2)
        End If
    Next A
    TxtRegInicial = EI + "000001"
    TxtRegFinal = EF + "999999"
    '****************************************************************************************************************************
    TxtRegEcfInicial = EI + "000001"
    TxtRegEcfFinal = EF + "999999"
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If TxtInicial = "" Then TxtInicial.SetFocus: Exit Sub
    If TxtFinal = "" Then TxtFinal.SetFocus: Exit Sub
    If PLstCount(ListaEmpresa) = 0 Then ListaEmpresa.SetFocus: Exit Sub
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    CmdAgrupar.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = MVal(TblConsLivEmpresa("RegApur"))
    RegApurAliq = MVal(TblConsLivEmpresa("AliquotaPadrao"))
    '****************************************************************************************************************************
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
    Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '********************************************* REGISTRO 10 ******************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 10 "
    '****************************************************************************************************************************
    Open PastaLinner + "ARQUIVO.010" For Output As #10
    Print #10, "10";                                                                                                                                 '001/002  TIPO 10
    MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
    Print #10, MascRet;                                                                                                                              '003/016  CNPJ
    MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
    If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
    If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
    If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
    Print #10, Left(Trim(MascRet) + Space(14), 14);                                                                                                  '017/030  IE
    Print #10, Left(TblConsEmpresa("Nome") + Space(35), 35);                                                                                         '031/065  RAZAO SOCIAL
    Print #10, Left(TblConsEmpresaCep("Nome") + Space(30), 30);                                                                                      '066/095  CIDADE
    Print #10, Left(TblConsEmpresaCep("Uf") + Space(2), 2);                                                                                          '096/097  UF
    MascTip = "##########": MascCpo = MStr(TblConsEmpresa("Fone")): Mascara
    Print #10, MascRet;                                                                                                                              '098/107  FONE
    Print #10, Format(MDataPri(TxtInicial), "YYYYMMDD");                                                                                             '108/115  DATA INICIAL
    Print #10, Format(MDataUlt(TxtInicial), "YYYYMMDD");                                                                                             '116/123  DATA FINAL
    If OptNormal.Value = True Then
        Print #10, "331";                                                                                                                                '124/126  COD.CONVENIO
    ElseIf OptRetTot.Value = True Then
        Print #10, "332";                                                                                                                                '124/126  COD.CONVENIO
    ElseIf OptRetAdi.Value = True Then
        Print #10, "333";                                                                                                                                '124/126  COD.CONVENIO
    End If
    Print #10,
    Close #10
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 11 *************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 11 "
    '****************************************************************************************************************************
    Open PastaLinner + "ARQUIVO.011" For Output As #11
    Print #11, "11";                                                                                                                                 '001/002  TIPO 11
    Print #11, Left(TblConsEmpresa("Endereco") + Space(34), 34);                                                                                     '003/036  ENDEREÇO
    MascTip = "#####": MascCpo = MStr(TblConsEmpresa("Numero")): Mascara
    Print #11, MascRet;                                                                                                                              '037/041  NUMERO
    Print #11, Space(22);                                                                                                                            '042/063  COMPLEMENTO
    Print #11, Left(TblConsEmpresa("Bairro") + Space(15), 15);                                                                                       '064/078  BAIRRO
    Print #11, TblConsEmpresa("Cep");                                                                                                                '079/086  CEP
    Print #11, Left(TblConsLivEmpresa("Contato") + Space(28), 28);                                                                                   '087/114  CONTATO
    MascTip = "############": MascCpo = MStr(TblConsEmpresa("Fone")): Mascara
    Print #11, MascRet;                                                                                                                              '115/126  FONE
    Print #11,
    Close #11
    If OptSaida.Value = True Then GeraSaida
    If OptEntrada.Value = True Then GeraEntrada
    CmdImpOk.Enabled = True
    CmdAgrupar.Enabled = True
End Sub
Private Sub GeraSaida()
    Dim i As Integer
    Dim Frete As Double
    Dim DespAces As Double
    Dim RegProd As String
    Dim vCFOP As String
    Dim vUltimoReg As String
    '****************************************************************************************************************************
    Seq = 0
    Seq50 = 0
    Seq51 = 0
    Seq53 = 0
    Seq54 = 0
    Seq60 = 0
    Seq61 = 0
    Seq65 = 0
    Seq70 = 0
    Seq74 = 0
    Seq75 = 0
    Seq85 = 0
    Seq86 = 0
    If ChkArq(50).Value = 1 Then Open PastaLinner + "ARQUIVO.050" For Output As #50
    If ChkArq(51).Value = 1 Then Open PastaLinner + "ARQUIVO.051" For Output As #51
    If ChkArq(53).Value = 1 Then Open PastaLinner + "ARQUIVO.053" For Output As #53
    If ChkArq(54).Value = 1 Then Open PastaLinner + "ARQUIVO.054" For Output As #54
    If ChkArq(60).Value = 1 Then Open PastaLinner + "ARQUIVO.060" For Output As #60
    If ChkArq(61).Value = 1 Then Open PastaLinner + "ARQUIVO.061" For Output As #61
    If ChkArq(65).Value = 1 Then Open PastaLinner + "ARQUIVO.065" For Output As #65
    If ChkArq(70).Value = 1 Then Open PastaLinner + "ARQUIVO.070" For Output As #70
    If ChkArq(74).Value = 1 Then Open PastaLinner + "ARQUIVO.074" For Output As #74
    If ChkArq(75).Value = 1 Then Open PastaLinner + "ARQUIVO.075" For Output As #75
    If ChkArq(85).Value = 1 Then Open PastaLinner + "ARQUIVO.085" For Output As #85
    If ChkArq(86).Value = 1 Then Open PastaLinner + "ARQUIVO.086" For Output As #86
    '****************************************************************************************************************************
    Me.Caption = "Processando : LIMPANDO LIVSINTEGRAPRO"
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSintegraPro"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivSintegraPro" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo,SintegraIpi AS Ipi,SintegraIcm AS Icms,SintegraReducao AS Reducao" + Chr(13)
    SQL = SQL + " FROM  CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr("AAAA")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivSintegraPro ON " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    ACC = 0
    If ChkArq(50).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Processando : VERIFICANDO QUANTIDADE DE REGISTROS"
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " Registro ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Aliquota ," + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase ," + Chr(13)
        SQL = SQL + " SUM(IcmsSt) AS IcmsSt ," + Chr(13)
        SQL = SQL + " SUM(IcmsISenTo) AS IcmsISenTo ," + Chr(13)
        SQL = SQL + " SUM(IcmsOutras) AS IcmsOutras ," + Chr(13)
        SQL = SQL + " SUM(IcmsIMpoSTo) AS IcmsIMpoSTo ," + Chr(13)
        SQL = SQL + " SUM(IpiBase) AS IpiBase ," + Chr(13)
        SQL = SQL + " SUM(IpiISenTo) AS IpiISenTo ," + Chr(13)
        SQL = SQL + " SUM(IpiOutras) AS IpiOutras ," + Chr(13)
        SQL = SQL + " SUM(IpiCredito) AS IpiCredito ," + Chr(13)
        SQL = SQL + " SUM(IpiIMpoSTo) AS IpiIMpoSTo " + Chr(13)
        SQL = SQL + " FROM VendaPedidoFiscais, CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND   Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + " AND   Registro IN(" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + " SELECT Registro FROM VendaPedido, " + TabelaDestinatario + ", CadMunicipio " + Chr(13)
        Else
            SQL = SQL + " SELECT Registro FROM VendaPedido, " + TabelaDestinatario + ", Cep " + Chr(13)
        End If
        SQL = SQL + "                  " + PLstSel("W", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Destinatario = " + TabelaDestinatario + ".Codigo " + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   " + TabelaDestinatario + ".CodMunicipio = REPLACE(CadMunicipio.Codigo,'-','') " + Chr(13)
            SQL = SQL + "               " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + "               AND   " + TabelaDestinatario + ".Cep = Cep.Codigo" + Chr(13)
            SQL = SQL + "               " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "                   AND   VendaPedido.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.DataPedido BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Cfop  NOT IN(" + MSqlStr("1352") + "," + MSqlStr("2352") + ")" + Chr(13)
       'SQL = SQL + "                   AND   SUBSTR(VendaPedido.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " GROUP BY Registro, VendaPedidoFiscais.Cfop, VendaPedidoFiscais.Aliquota " + Chr(13)
        SQL = SQL + " ORDER BY Registro " + Chr(13)
        '************************************************************************************************************************
        Me.Caption = "Processando : LENDO REGISTROS"
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsVendaPedidoFiscais = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoFiscais.EOF) Then
            TblConsVendaPedidoFiscais.MoveFirst
            RegProd = 0
            While Not (TblConsVendaPedidoFiscais.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT * FROM VendaPedido " + Chr(13)
                SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsVendaPedidoFiscais("Registro"))
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM " + TabelaDestinatario + " WHERE Codigo = " + MSqlStr(TblConsVendaPedido("Destinatario"))
                Set TblConsDestinatario = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If TblConsDestinatario.EOF Then
                    Ms = "Registro: " & TblConsVendaPedidoFiscais("Registro") & " esta com Codigo: "
                    Ms = Ms + TblConsVendaPedido("Destinatario") & " na Tabela Destinario, Verificar!!!!"
                    MsgBox Ms, vbInformation, "Aviso..."
                    Set TblConsVendaPedido = Nothing
                    Set TblConsDestinatario = Nothing
                    Screen.MousePointer = 0
                    Close
                    Unload Me
                    Exit Sub
                End If
1000
                SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(Replace(TblConsDestinatario("Cep"), "-", ""))
                Set TblConsDestinatarioCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If TblConsDestinatarioCep.EOF Then
                    SQL = "INSERT INTO Cep (Codigo,Nome,UF) VALUES(" + MSqlStr(Replace(TblConsDestinatario("Cep"), "-", "")) + ",'CEP NÃO CADASTRADO','UF')"
                    AbreTabela.SqlSELECT (SQL)
                    GoTo 1000
                End If
                UfOK = False
                For A = 0 To ListaUf.ListCount - 1
                    If TblConsDestinatarioCep("Uf") = ListaUf.List(A) And ListaUf.Selected(A) = True Then
                        UfOK = True
                        Exit For
                    End If
                Next A
                '****************************************************************************************************************
                '********************************* REGISTRO TIPO 50 *************************************************************
                '****************************************************************************************************************
                '********************************* COMPLEMENTO DE ICMS E IPI ****************************************************
                '****************************************************************************************************************
                If Not (IsNull(TblConsVendaPedido("Complemento"))) Or Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Or (UfOK = True And TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") <> 0) Then
                    '************************************************************************************************************
                    Print #50, "50"; ;                                                                                                  '001/002  TIPO 50
                    MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                    Print #50, MascRet;                                                                                                 '003/016  CNPJCPF
                    If Left(Trim(TblConsDestinatario("IeRg")), 1) <> "P" Then
                        If TblConsDestinatario("FisJur") = "J" And Trim(TblConsDestinatario("IeRg")) <> "ISENTO" Then
                            MascTip = "99999999999999": MascCpo = MStr(Trim(TblConsDestinatario("IeRg"))): Mascara
                            If Left(Trim(TblConsDestinatario("IeRg")), 1) = "0" And Mid(Trim(TblConsDestinatario("IeRg")), 2, 1) <> "0" Then
                                MascRet = "0" + Trim(MascRet)
                            End If
                            If Left(Trim(TblConsDestinatario("IeRg")), 2) = "00" And Mid(Trim(TblConsDestinatario("IeRg")), 3, 1) <> "0" Then
                                MascRet = "00" + Trim(MascRet)
                            End If
                            If Left(Trim(TblConsDestinatario("IeRg")), 3) = "000" Then
                                MascRet = "000" + Trim(MascRet)
                            End If
                            Print #50, Left(Trim(MascRet) + Space(14), 14);                                                             '017/030  IE
                        Else
                            Print #50, Left("ISENTO" + Space(14), 14);                                                                  '017/030  IE
                        End If
                    Else
                        IeRg = ""
                        For A = 1 To Len(Trim(TblConsDestinatario("IeRg")))
                            If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) = "P" Then
                                IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                            End If
                            If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) >= "0" And Mid(Trim(TblConsDestinatario("IeRg")), A, 1) <= "9" Then
                                IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                            End If
                        Next A
                        Print #50, Left(IeRg + Space(14), 14);                                                                          '017/030  IE
                    End If
                    Print #50, Format(TblConsVendaPedido("DataPedido"), "YYYYMMDD");                                                    '031/038  DATA
                    Print #50, TblConsDestinatarioCep("Uf");                                                                            '039/040  UF
                    If MNull(TblConsVendaPedido("ChaveNfe")) <> "" Then
                        Print #50, "55";                                                                                                '041/042  MODELO
                    Else
                        Print #50, "01";                                                                                                '041/042  MODELO
                    End If
                    Serie = ""
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If Left(Trim(TblConsVendaPedido("Serie")), 1) < "0" Or Left(Trim(TblConsVendaPedido("Serie")), 1) > "9" Then
                            Serie = ""
                        Else
                            Serie = TblConsVendaPedido("Serie")
                        End If
                    End If
                    If MVal(Serie) = 0 Then
                       Serie = ""
                    End If
                    Print #50, Left(Serie + Space(3), 3);                                                                               '043/045  SERIE
                    Print #50, Right(TblConsVendaPedido("Nota"), 6);                                                                    '046/051  NOTA
                    Print #50, TblConsVendaPedidoFiscais("Cfop");                                                                       '052/055  CFOP
                    Print #50, "P";                                                                                                     '056/056  CFOP
                    If Right(TblConsVendaPedidoFiscais("Cfop"), 3) = "929" Then
                        VrContabil = TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") + TblConsVendaPedidoFiscais("IpiCredito")
                        Print #50, PFormat(0, "#############");                                                                        '057/069  VALOR TOTAL
                        Print #50, PFormat(0, "#############");                                                                        '070/082  BASE CALCULO
                        Print #50, PFormat(0, "#############");                                                                        '083/095  VALOR DO ICMS
                        Print #50, PFormat(0, "#############");                                                                        '096/108  ISENTO NAO TRIBUTADO
                        Print #50, PFormat(0, "#############");                                                                        '109/121  OUTRAS
                        Print #50, PFormat(0, "####");                                                                                 '122/125  ALIQUOTA
                    Else
                        If IsNull(TblConsVendaPedido("Complemento")) Then
                            ' Para CFOP 5411 e 6411 Soma IcmsST no ValorContabil
                            If Right(TblConsVendaPedidoFiscais("Cfop"), 3) = "411" Then
                                VrContabil = TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") + TblConsVendaPedidoFiscais("IpiCredito") + MNull(TblConsVendaPedidoFiscais("IcmsST"))
                            Else
                                VrContabil = TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") + TblConsVendaPedidoFiscais("IpiCredito")
                            End If
                            Print #50, PFormat(VrContabil * 100, "#############");                                                     '057/069  VALOR TOTAL
                            If RegApur = 0 Then
                               Print #50, PFormat(0, "#############");                                                                 '070/082  BASE CALCULO
                            Else
                               Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsBase") * 100, "#############");
                            End If
                            If RegApur = 0 And RegApurAliq = 0 Then
                               Print #50, PFormat(0, "#############");                                                                 '083/095  VALOR DO ICMS
                            Else
                               Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsImposto") * 100, "#############");
                            End If
                            If RegApur = 0 Then
                               Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsBase") * 100 + TblConsVendaPedidoFiscais("IcmsIsento") * 100, "#############"); '096/108  ISENTO NAO TRIBUTADO
                            Else
                               Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsIsento") * 100, "#############");
                            End If
                            'Para CFOP 5411 e 6411 Soma IcmsST no ValorOutras
                            If Right(TblConsVendaPedidoFiscais("Cfop"), 3) = "411" Then
                                Print #50, PFormat((TblConsVendaPedidoFiscais("IcmsOutras") + MNull(TblConsVendaPedidoFiscais("IcmsST"))) * 100, "#############");                        '109/121  OUTRAS
                            Else
                                Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsOutras") * 100, "#############");                    '109/121  OUTRAS
                            End If
                            Print #50, PFormat(TblConsVendaPedidoFiscais("Aliquota") * 100, "####");                                   '122/125  ALIQUOTA
                        Else
                            VrContabil = TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") + TblConsVendaPedidoFiscais("IpiCredito")
                            Print #50, PFormat(VrContabil * 100, "#############");                                                     '057/069  VALOR TOTAL
                            Print #50, PFormat(0, "#############");                                                                    '070/082  BASE CALCULO
                            Print #50, PFormat(TblConsVendaPedido("Icms") * 100, "#############");                                     '083/095  VALOR DO ICMS
                            Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsIsento") * 100, "#############");                        '096/108  ISENTO NAO TRIBUTADO
                            Print #50, PFormat(TblConsVendaPedidoFiscais("IcmsOutras") * 100, "#############");                        '109/121  OUTRAS
                            Print #50, PFormat(TblConsVendaPedidoFiscais("Aliquota") * 100, "####");                                   '122/125  ALIQUOTA                                                                                        '122/125  ALIQUOTA
                        End If
                    End If
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        Print #50, "S"                                                                                                  '126/126  CANCELADA
                    Else
                        Print #50, "N"
                    End If
                    Seq50 = Seq50 + 1
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 51 *************************************************************
                    '************************************************************************************************************
                    If Not (IsNull(TblConsVendaPedido("Complemento"))) And ChkArq(51).Value = 1 Then
                        If Not (IsNull(TblConsVendaPedido("Complemento"))) Or TblConsVendaPedidoFiscais("IpiBase") <> 0 Then
                            Print #51, "51";                                                                                                           '001/002  TIPO 51
                            MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                            Print #51, MascRet;                                                                                                        '003/016  CNPJCPF
                            If Left(Trim(TblConsDestinatario("IeRg")), 1) <> "P" Then
                                If TblConsDestinatario("FisJur") = "J" And Trim(TblConsDestinatario("IeRg")) <> "ISENTO" Then
                                    MascTip = "99999999999999": MascCpo = MStr(Trim(TblConsDestinatario("IeRg"))): Mascara
                                    If Left(Trim(TblConsDestinatario("IeRg")), 1) = "0" And Mid(Trim(TblConsDestinatario("IeRg")), 2, 1) <> "0" Then
                                        MascRet = "0" + Trim(MascRet)
                                    End If
                                    If Left(Trim(TblConsDestinatario("IeRg")), 2) = "00" And Mid(Trim(TblConsDestinatario("IeRg")), 3, 1) <> "0" Then
                                        MascRet = "00" + Trim(MascRet)
                                    End If
                                    If Left(Trim(TblConsDestinatario("IeRg")), 3) = "000" Then
                                        MascRet = "000" + Trim(MascRet)
                                    End If
                                    Print #51, Left(Trim(MascRet) + Space(14), 14);                                                                    '017/030  IE
                                Else
                                    Print #51, Left("ISENTO" + Space(14), 14);                                                                         '017/030  IE
                                End If
                            Else
                                IeRg = ""
                                For A = 1 To Len(Trim(TblConsDestinatario("IeRg")))
                                    If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) = "P" Then
                                        IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                                    End If
                                    If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) >= "0" And Mid(Trim(TblConsDestinatario("IeRg")), A, 1) <= "9" Then
                                        IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                                    End If
                                Next A
                                Print #51, Left(IeRg + Space(14), 14);                                                                                 '017/030  IE
                            End If
                            Print #51, Format(TblConsVendaPedido("DataPedido"), "YYYYMMDD");                                                           '031/038  DATA
                            Print #51, TblConsDestinatarioCep("Uf");                                                                                   '039/040  UF
                            Serie = ""
                            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                                If Left(Trim(TblConsVendaPedido("Serie")), 1) < "0" Or Left(Trim(TblConsVendaPedido("Serie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsVendaPedido("Serie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #51, Left(Serie + Space(3), 3);                                                                                      '041/043  SERIE
                            'Print #51, TblConsVendaPedido("Nota");                                                                                     '044/049  NOTA
                            Print #51, Right(TblConsVendaPedido("Nota"), 6);                                                                           '044/049  NOTA
                            Print #51, TblConsVendaPedidoFiscais("Cfop");                                                                              '050/053  CFOP
                            If Not (IsNull(TblConsVendaPedido("Complemento"))) Then
                                Print #51, PFormat(TblConsVendaPedido("Ipi") * 100, "#############");                                                  '054/066  VALOR TOTAL IPI
                                Print #51, PFormat(TblConsVendaPedido("Ipi") * 100, "#############");                                                  '067/079  VALOR DO IPI
                            Else
                                Print #51, PFormat(TblConsVendaPedidoFiscais("IpiBase") * 100, "#############");                                       '054/066  VALOR TOTAL IPI
                                Print #51, PFormat(TblConsVendaPedidoFiscais("IpiImposto") * 100, "#############");                                    '067/079  VALOR DO IPI
                            End If
                            Print #51, PFormat(TblConsVendaPedidoFiscais("IpiIsento") * 100, "#############");                                         '080/092  ISENTO NAO TRIBUTADO
                            Print #51, PFormat(TblConsVendaPedidoFiscais("IpiOutras") * 100, "#############");                                         '093/105  OUTRAS
                            Print #51, Space(20);                                                                                                      '106/125  ALIQUOTA
                            If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                                Print #51, "S"                                                                                                         '126/126  CANCELADA
                            Else
                                Print #51, "N"
                            End If
                            Seq51 = Seq51 + 1
                        End If
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 53 *************************************************************
                    '************************************************************************************************************
                    If ChkArq(53).Value = 1 Then
                        If TblConsVendaPedidoFiscais("IcmsST") <> 0 Then
                            Print #53, "53"; ;                                                                                                         '001/002  TIPO 53
                            MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                            Print #53, MascRet;                                                                                                        '003/016  CNPJCPF
                            If Left(Trim(TblConsDestinatario("IeRg")), 1) <> "P" Then
                                If TblConsDestinatario("FisJur") = "J" And Trim(TblConsDestinatario("IeRg")) <> "ISENTO" Then
                                    MascTip = "99999999999999": MascCpo = MStr(Trim(TblConsDestinatario("IeRg"))): Mascara
                                    If Left(Trim(TblConsDestinatario("IeRg")), 1) = "0" And Mid(Trim(TblConsDestinatario("IeRg")), 2, 1) <> "0" Then
                                        MascRet = "0" + Trim(MascRet)
                                    End If
                                    If Left(Trim(TblConsDestinatario("IeRg")), 2) = "00" And Mid(Trim(TblConsDestinatario("IeRg")), 3, 1) <> "0" Then
                                        MascRet = "00" + Trim(MascRet)
                                    End If
                                    If Left(Trim(TblConsDestinatario("IeRg")), 3) = "000" Then
                                        MascRet = "000" + Trim(MascRet)
                                    End If
                                    Print #53, Left(Trim(MascRet) + Space(14), 14);                                                                    '017/030  IE
                                Else
                                    Print #53, Left("ISENTO" + Space(14), 14);                                                                         '017/030  IE
                                End If
                            Else
                                IeRg = ""
                                For A = 1 To Len(Trim(TblConsDestinatario("IeRg")))
                                    If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) = "P" Then
                                        IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                                    End If
                                    If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) >= "0" And Mid(Trim(TblConsDestinatario("IeRg")), A, 1) <= "9" Then
                                        IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                                    End If
                                Next A
                                Print #53, Left(IeRg + Space(14), 14);                                                                                 '017/030  IE
                            End If
                            Print #53, Format(TblConsVendaPedido("DataPedido"), "YYYYMMDD");                                                           '031/038  DATA
                            Print #53, TblConsDestinatarioCep("Uf");                                                                                   '039/040  UF
                            If MNull(TblConsVendaPedido("ChaveNfe")) <> "" Then
                                Print #53, "55";                                                                                                       '041/042  MODELO
                            Else
                                Print #53, "01";                                                                                                       '041/042  MODELO
                            End If
                            Serie = ""
                            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                                If Left(Trim(TblConsVendaPedido("Serie")), 1) < "0" Or Left(Trim(TblConsVendaPedido("Serie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsVendaPedido("Serie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #53, Left(Serie + Space(3), 3);                                                                                      '043/045  SERIE
                            'Print #53, TblConsVendaPedido("Nota");                                                                                     '046/051  NOTA
                            Print #53, Right(TblConsVendaPedido("Nota"), 6);                                                                           '046/051  NOTA
                            Print #53, TblConsVendaPedidoFiscais("Cfop");                                                                              '052/055  CFOP
                            Print #53, "P";                                                                                                            '056/056  CFOP
                            Print #53, PFormat(TblConsVendaPedidoFiscais("IcmsSt") * 100, "#############");                                            '057/069  BASE DE CALCULO ST
                            Print #53, PFormat(TblConsVendaPedido("IcmsSt") * 100, "#############");                                                   '070/082  ICMS RETIDO
                            Print #53, PFormat(TblConsVendaPedido("DespAces") * 100, "#############");                                                 '083/095  DESPESAS ACESSORIAS
                            If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                                Print #53, "S";                                                                                                        '096/096  CANCELADA
                            Else
                                Print #53, "N";
                            End If
                            Print #53, Space(30)
                            Seq53 = Seq53 + 1
                        End If
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 54 *************************************************************
                    '************************************************************************************************************
                    If ChkArq(54).Value = 1 Then
                        ' Alterado para não gerar Registro 54 para CFOP 929
                        If Right(TblConsVendaPedidoFiscais("Cfop"), 3) <> "929" And MVal(RegProd) <> 0 Then
                            SQL = " SELECT * " + Chr(13)
                            SQL = SQL + "FROM VendaPedidoItem " + Chr(13)
                            SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsVendaPedidoFiscais("Registro"))
                            SQL = SQL + " AND   Icms =" + MSqlNum(TblConsVendaPedidoFiscais("Aliquota"))
                            SQL = SQL + " AND   Cfop =" + MSqlStr(TblConsVendaPedidoFiscais("Cfop")) + Chr(13)
                            Set TblConsVendaPedidoItem = AbreTabela.SqlSELECT(SQL)
                            '****************************************************************************************************
                            Frete = 0
                            If Not (TblConsVendaPedidoItem.EOF) Then
                                TblConsVendaPedidoItem.MoveFirst
                                While Not (TblConsVendaPedidoItem.EOF)
                                    SQL = " SELECT Situacao FROM CadProduto WHERE Codigo = " + MSqlStr(TblConsVendaPedidoItem("Produto"))
                                    Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
                                    '********************************************************************************************
                                    Print #54, "54"; ;                                                                                                  '001/002  TIPO 54
                                    MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                                    Print #54, MascRet;                                                                                                 '003/016  CNPJCPF
                                    If MNull(TblConsVendaPedido("ChaveNfe")) <> "" Then
                                        Print #54, "55";                                                                                                '017/018  MODELO
                                    Else
                                        Print #54, "01";                                                                                                '017/018  MODELO
                                    End If
                                    Serie = ""
                                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                                        If Left(Trim(TblConsVendaPedido("Serie")), 1) < "0" Or Left(Trim(TblConsVendaPedido("Serie")), 1) > "9" Then
                                            Serie = ""
                                        Else
                                            Serie = TblConsVendaPedido("Serie")
                                        End If
                                    End If
                                    If MVal(Serie) = 0 Then
                                       Serie = ""
                                    End If
                                    Print #54, Left(Serie + Space(3), 3);                                                                               '019/021  SERIE
                                    Print #54, Right(TblConsVendaPedido("Nota"), 6);                                                                    '022/027  NOTA
                                    Print #54, TblConsVendaPedidoFiscais("Cfop");                                                                       '028/031  CFOP
                                    If Not (IsNull(TblConsVendaPedidoItem("CST"))) Then
                                         Print #54, TblConsVendaPedidoItem("CST");                                                                      '032/034  SITUAÇÃO
                                    Else
                                        Print #54, TblConsProduto("Situacao");                                                                          '032/034  SITUAÇÃO
                                    End If
                                    '********************************************************************************************
                                    Print #54, "@@@";                                                                                                   '035/037  SEQUENCIA
                                    Print #54, Left(MCod(TblConsVendaPedidoItem("Produto"), "P") + Space(14), 14);                                      '038/051  CODIGO PRODUTO
                                    MascTip = "###########": MascCpo = MStr(TblConsVendaPedidoItem("Quantidade") * 1000): Mascara
                                    Print #54, MascRet;                                                                                                 '052/062  QUANTIDADE
                                    '********************************************************************************************
                                    If SuperusIntegracao = True Then
                                        Print #54, MFormat(TblConsVendaPedidoItem("Total") * 100, "############");                                      '063/074  VALOR BRUTO
                                    Else
                                        Print #54, MFormat((TblConsVendaPedidoItem("Total") + TblConsVendaPedidoItem("ValorSt")) * 100, "############");
                                    End If
                                    Print #54, MFormat(TblConsVendaPedidoItem("Desconto") * 100, "############");                                       '075/086  DESCONTO + DESPESAS ACESSORIAS
                                    '********************************************************************************************
                                    If Right(TblConsVendaPedidoFiscais("Cfop"), 3) = "929" Then
                                        Print #54, MFormat(0, "############");                                                                           '087/098  BASE ICMS
                                    Else
                                        Print #54, MFormat((TblConsVendaPedidoItem("BaseIcms")) * 100, "############");
                                    End If
                                    '********************************************************************************************
                                    Print #54, MFormat(0, "############");                                                                             '099/110  BASE PARA SUBST.TRIB
                                    Print #54, MFormat(TblConsVendaPedidoItem("Ipi") * 100, "############");                                           '111/122  IPI
                                    '********************************************************************************************
                                    If Right(TblConsVendaPedidoFiscais("Cfop"), 3) = "929" Then
                                        Print #54, MFormat(0, "####")                                                                                  '123/126  ALIQ.ICMS
                                    Else
                                        Print #54, MFormat(TblConsVendaPedidoItem("Icms") * 100, "####")                                               '123/126  ALIQ.ICMS
                                    End If
                                    '********************************************************************************************
                                    Set TblConsProduto = Nothing
                                    Seq54 = Seq54 + 1
                                    '********************************************************************************************
                                    SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                                    SQL = SQL + " WHERE Codigo =" + MSqlStr(TblConsVendaPedidoItem("Produto"))
                                    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                                    If TblConsPro.EOF Then
                                        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                                        If MVal(TblConsVendaPedidoItem("BaseIpi")) <> 0 Then
                                            PerIpi = MVal(TblConsVendaPedidoItem("Ipi")) / MVal(TblConsVendaPedidoItem("BaseIpi")) * 100
                                        Else
                                            PerIpi = 0
                                        End If
                                        SQL = SQL + MSqlStr(TblConsVendaPedidoItem("Produto")) + ","
                                        SQL = SQL + MSqlNum(PerIpi) + ","
                                        SQL = SQL + MSqlNum(TblConsVendaPedidoItem("Icms")) + ","
                                        SQL = SQL + MSqlNum(TblConsVendaPedidoItem("Reducao")) + ")"
                                        AbreTabela.SqlSELECT (SQL)
                                    End If
                                    Set TblConsPro = Nothing
                                    '********************************************************************************************
                                    TblConsVendaPedidoItem.MoveNext
                                Wend
                            End If
                        End If
                        RegProd = IIf(IsNull(TblConsVendaPedidoFiscais("Registro")), "", TblConsVendaPedidoFiscais("Registro"))
                        vCFOP = IIf(IsNull(TblConsVendaPedidoFiscais("Cfop")), "", TblConsVendaPedidoFiscais("Cfop"))
                    End If
                End If
                Set TblConsDestinatario = Nothing
                Set TblConsDestinatarioCep = Nothing
                TblConsVendaPedidoFiscais.MoveNext
                If (ChkArq(54).Value = 1) And (Right(vCFOP, 3) <> "929") And MVal(RegProd) <> 0 Then
                    If TblConsVendaPedidoFiscais.EOF Then
                        vUltimoReg = ""
                    Else
                        vUltimoReg = Trim(IIf(IsNull(TblConsVendaPedidoFiscais("Registro")), "", TblConsVendaPedidoFiscais("Registro")))
                    End If
                    If RegProd <> vUltimoReg Then
                        SQL = " SELECT SUM (SegFrete) As Frete FROM VendaPedidoItem " + Chr(13)
                        SQL = SQL + " WHERE Registro =" + MSqlStr(RegProd) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        Frete = IIf(IsNull(TblCons("Frete")), 0, TblCons("Frete"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        SQL = " SELECT * FROM VendaPedido " + Chr(13)
                        SQL = SQL + " WHERE Registro =" + MSqlStr(RegProd)
                        Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        SQL = "SELECT * FROM " + TabelaDestinatario + " WHERE Codigo = " + MSqlStr(TblConsVendaPedido("Destinatario"))
                        Set TblConsDestinatario = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        If Frete <> 0 Then
                            Print #54, "54"; ;                                                                                                  '001/002  TIPO 54
                            MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                            Print #54, MascRet;                                                                                                 '003/016  CNPJCPF
                            Print #54, "01";                                                                                                    '017/018  MODELO
                            Serie = ""
                            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                                If Left(Trim(TblConsVendaPedido("Serie")), 1) < "0" Or Left(Trim(TblConsVendaPedido("Serie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsVendaPedido("Serie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #54, Left(Serie + Space(3), 3);                                                                               '019/021  SERIE
                            Print #54, Right(TblConsVendaPedido("Nota"), 6);                                                                    '022/027  NOTA
                            Print #54, Trim(vCFOP);
                            Print #54, Space(3) + "991" + Space(14);
                            Print #54, MFormat(0, "###########");
                            Print #54, MFormat(0, "############");
                            Print #54, MFormat(Frete * 100, "############");
                            Print #54, MFormat(0, "########################################")
                            Seq54 = Seq54 + 1
                        End If
                        Set TblConsVendaPedido = Nothing
                        Set TblConsDestinatario = Nothing
                    End If
                End If
            Wend
        End If
        Set TblConsVendaPedidoFiscais = Nothing
    End If
    If ChkArq(60).Value = 1 Then
        For i = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(i) = True Then
                SQL = "SELECT Cep.UF FROM CadEmpresa, Cep" + Chr(13)
                SQL = SQL + " WHERE CadEmpresa.Cep=Cep.Codigo" + Chr(13)
                SQL = SQL + " AND CadEmpresa.Codigo=" + MSqlStr(Left(ListaEmpresa.List(i), 2)) + Chr(13)
                SQL = SQL + " ORDER BY CadEmpresa.Codigo"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF = False Then
                    UfOK = False
                    For A = 0 To ListaUf.ListCount - 1
                        If TblCons("Uf") = ListaUf.List(A) And ListaUf.Selected(A) = True Then
                            UfOK = True
                            Exit For
                        End If
                    Next A
                End If
                If UfOK = True Then
                    Exit For
                End If
            End If
        Next i
        If UfOK = True Then
            '********************************************************************************************************************
            Me.Caption = "Processando : VERIFICANDO QUANTIDADE DE REGISTROS"
            '********************************************************************************************************************
            SQL = "SELECT VendaEcf.* " + Chr(13)
            SQL = SQL + " FROM VendaEcf, CadTipoMovimento,LivEcf" + Chr(13)
            SQL = SQL + " WHERE VendaEcf.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            SQL = SQL + " AND   VendaEcf.Empresa = LivEcf.Empresa " + Chr(13)
            SQL = SQL + " AND   VendaEcf.Ecf = LivEcf.Ecf " + Chr(13)
            SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
            SQL = SQL + " AND   VendaEcf.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
            If ChkSat.Value = 0 Then
                SQL = SQL + " AND   LivEcf.Tipo NOT IN ('59','65')" + Chr(13)
            End If
            SQL = SQL + " AND   VendaEcf.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   VendaEcf.GerencialOk IS NULL" + Chr(13)
            SQL = SQL + " ORDER BY VendaEcf.Data,VendaEcf.Ecf"
            '********************************************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '********************************************************************************************************************
            Me.Caption = "Processando : LENDO REGISTROS ECF"
            '********************************************************************************************************************
            Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVendaEcf.EOF) Then
                TblConsVendaEcf.MoveFirst
                While Not (TblConsVendaEcf.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 60 *************************************************************
                    '************************************************************************************************************
                    SQL = " SELECT * FROM LivEcf" + Chr(13)
                    SQL = SQL + "  WHERE Empresa = " + MSqlStr(TblConsVendaEcf("Empresa")) + Chr(13)
                    SQL = SQL + "  AND   Ecf = " + MSqlStr(TblConsVendaEcf("Ecf")) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Me.Hide
                        MsgBox "Não Cadastrado ECF:" + TblConsVendaEcf("Ecf") + " para empresa:" + TblConsVendaEcf("Empresa"), vbExclamation, "Atenção ! ! !"
                        Me.Show: DoEvents
                        Serial = Space(20)
                        TipoModelo = "2D"
                    Else
                        Serial = Left(TblCons("Serial") + Space(20), 20)
                        TipoModelo = TblCons("Tipo")
                        If TipoModelo = "02" Then TipoModelo = "2D"
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    Print #60, "60";                                                                                                                     '001/002  TIPO 60
                    Print #60, "M";                                                                                                                      '003/003  SUBTIPO
                    Print #60, Format(TblConsVendaEcf("Data"), "YYYYMMDD");                                                                              '004/011  DATA
                    Print #60, Serial;                                                                                                                   '012/031  SERIAL
                    Print #60, TblConsVendaEcf("Ecf");                                                                                                   '032/034  ORDEM
                    Print #60, TipoModelo;                                                                                                               '035/036  MODELO
                    Print #60, TblConsVendaEcf("Inicial");                                                                                               '037/042  INICIAL
                    Print #60, MFormat(TblConsVendaEcf("Final"), "######");                                                                              '043/048  FINAL
                    Print #60, MFormat(TblConsVendaEcf("ContadorZ"), "######");                                                                          '049/054  REDUÇÃO Z
                    '************************************************************************************************************
                    '***************************** REGISTRO 75 ECF **************************************************************
                    '************************************************************************************************************
                    If ChkArq(75).Value = 1 And (ChkArq(62).Value = 1 Or ChkArq(63).Value = 1 Or ChkArq(64).Value = 1) Then
                        SQL = "SELECT * FROM VendaEcfCupomItem " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
                        SQL = SQL + " AND   Produto NOT IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro)" + Chr(13)
                        SQL = SQL + " AND   Total > " + MSqlNum(0) + Chr(13)
                        Set TblCons75 = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        Termometro2.Value = 0
                        Termometro2.Min = 0
                        Termometro2.Max = PSqlCount(SQL)
                        Termometro2.Visible = True
                        '********************************************************************************************************
                        While Not TblCons75.EOF
                            '****************************************************************************************************
                            Termometro2.Value = Termometro2.Value + 1: DoEvents
                            '****************************************************************************************************
                            SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                            SQL = SQL + " WHERE Codigo =" + MSqlStr(TblCons75("Produto"))
                            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                            If TblConsPro.EOF Then
                                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                                PerIpi = 0
                                SQL = SQL + MSqlStr(TblCons75("Produto")) + ","
                                SQL = SQL + MSqlNum(PerIpi) + ","
                                SQL = SQL + MSqlNum(TblCons75("Aliquota")) + ","
                                SQL = SQL + MSqlNum(0) + ")"
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsPro = Nothing
                            TblCons75.MoveNext
                        Wend
                        Set TblCons75 = Nothing
                    End If
                    Termometro2.Visible = False
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 60 *************************************************************
                    '************************************************************************************************************
                    Print #60, MFormat(TblConsVendaEcf("Contador"), "###");                                                                              '055/057  CRO
                    Print #60, MFormat(TblConsVendaEcf("ValorTotal") * 100, "################");                                                         '058/073  VENDA DO DIA
                    Print #60, MFormat(TblConsVendaEcf("GTFinal") * 100, "################");                                                            '074/089  TOTALIZADOR
                    Print #60, Space(37)                                                                                                                 '090/126  BRANCOS
                    '************************************************************************************************************
                    Seq60 = Seq60 + 1
                    '************************************************************************************************************
                    If TblConsVendaEcf("Cancelado") <> 0 Then
                        '********************************************************************************************************
                        Print #60, "60";                                                                                                                 '001/002  TIPO 60
                        Print #60, "A";                                                                                                                  '003/003  SUBTIPO
                        Print #60, Format(TblConsVendaEcf("Data"), "YYYYMMDD");                                                                          '004/011  DATA
                        Print #60, Serial;                                                                                                               '012/031  SERIAL
                        Print #60, "CANC";                                                                                                               '032/035  SIT./ALIQUOTA
                        Print #60, MFormat(TblConsVendaEcf("Cancelado") * 100, "############");                                                          '036/047  VALOR TOTAL
                        Print #60, Space(79)                                                                                                             '048/126  BRANCOS
                        '********************************************************************************************************
                        Seq60 = Seq60 + 1
                        '********************************************************************************************************
                    End If
                    '************************************************************************************************************
                    If TblConsVendaEcf("DescontoRateio") <> 0 Then
                        '********************************************************************************************************
                        Print #60, "60";                                                                                                                 '001/002  TIPO 60
                        Print #60, "A";                                                                                                                  '003/003  SUBTIPO
                        Print #60, Format(TblConsVendaEcf("Data"), "YYYYMMDD");                                                                          '004/011  DATA
                        Print #60, Serial;                                                                                                               '012/031  SERIAL
                        Print #60, "DESC";                                                                                                               '032/035  SIT./ALIQUOTA
                        Print #60, MFormat(TblConsVendaEcf("DescontoRateio") * 100, "############");                                                     '036/047  VALOR TOTAL
                        Print #60, Space(79)                                                                                                             '048/126  BRANCOS
                        '********************************************************************************************************
                        Seq60 = Seq60 + 1
                        '********************************************************************************************************
                    End If
                    '************************************************************************************************************
                    Registro60A
                    '************************************************************************************************************
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 60D ************************************************************
                    '************************************************************************************************************
                    If ChkArq(62).Value = 1 Then
                        SQL = " SELECT " + MSqlStr("60D") + "AS Tipo," + Chr(13)
                        SQL = SQL + " C.Data AS Data ," + Chr(13)
                        SQL = SQL + " SUBSTR(L.Serial,1,20) AS Serial," + Chr(13)
                        SQL = SQL + " P.Codigo AS Produto," + Chr(13)
                        SQL = SQL + " SUM(I.Quantidade) AS Quantidade," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS Total," + Chr(13)
                        SQL = SQL + " DECODE(I.Aliquota,0,0,SUM(I.Total)) AS BaseIcms ," + Chr(13)
                        SQL = SQL + " I.Aliquota AS Aliquota," + Chr(13)
                        SQL = SQL + " I.Cst AS Cst," + Chr(13)
                        SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
                        SQL = SQL + " FROM LivEcf L,VendaEcf C,VendaEcfCupomItem I,CadProduto P" + Chr(13)
                        SQL = SQL + " WHERE C.Ecf = L.Ecf" + Chr(13)
                        SQL = SQL + " AND   I.Registro = C.Registro" + Chr(13)
                        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                        SQL = SQL + " AND L.Empresa = C.Empresa" + Chr(13)
                        SQL = SQL + " AND C.Registro = " + TblConsVendaEcf("Registro") + Chr(13)
                        SQL = SQL + " AND I.Total > " + MSqlNum("0") + Chr(13)
                        SQL = SQL + " GROUP BY C.Data, L.Serial, I.Aliquota, I.Cst, P.Codigo"
                        Set TblCons60D = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        Termometro2.Value = 0
                        Termometro2.Min = 0
                        Termometro2.Max = PSqlCount(SQL)
                        Termometro2.Visible = True
                        '********************************************************************************************************
                        While Not TblCons60D.EOF
                            '****************************************************************************************************
                            Termometro2.Value = Termometro2.Value + 1: DoEvents
                            '****************************************************************************************************
                            Print #60, TblCons60D("Tipo");
                            Print #60, Format(TblCons60D("Data"), "YYYYMMDD");
                            Print #60, Left(TblCons60D("Serial") + Space(20), 20);
                            Print #60, Left(MCod(TblCons60D("Produto"), "P") + Space(14), 14);
                            Print #60, MFormat(TblCons60D("Quantidade") * 1000, "#############");
                            Print #60, MFormat(TblCons60D("Total") * 100, "################");
                            Print #60, MFormat(TblCons60D("BaseIcms") * 100, "################");
                            If TblCons60D("Aliquota") <> 0 Then
                                Print #60, MFormat(TblCons60D("Aliquota") * 100, "####");
                            Else
                                If TblCons60D("Cst") = "060" Or TblCons60D("Cst") = "030" Or TblCons60D("Cst") = "070" Then
                                    Print #60, "F   ";
                                End If
                                If TblCons60D("Cst") = "040" Or TblCons60D("Cst") = "090" Then
                                    Print #60, "I   ";
                                End If
                                If TblCons60D("Cst") = "041" Or TblCons60D("Cst") = "050" Then
                                    Print #60, "N   ";
                                End If
                            End If
                            Print #60, MFormat(TblCons60D("ValorIcms") * 100, "#############");
                            Print #60, Space(19)
                            Seq60 = Seq60 + 1
                            TblCons60D.MoveNext
                        Wend
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 60I ************************************************************
                    '************************************************************************************************************
                    If ChkArq(63).Value = 1 Then
                        SQL = " SELECT * " + Chr(13)
                        SQL = SQL + "  FROM (SELECT '60I' AS Tipo, " + Chr(13)
                        SQL = SQL + "              C.Data AS Data, " + Chr(13)
                        SQL = SQL + "              SUBSTR(L.Serial, 1, 20) AS Serial, " + Chr(13)
                        SQL = SQL + "              " + MSqlStr(TipoModelo) + " AS Modelo, " + Chr(13)
                        SQL = SQL + "              I.Cupom, " + Chr(13)
                        SQL = SQL + "              I.Sequencia, " + Chr(13)
                        SQL = SQL + "              P.Codigo Produto, " + Chr(13)
                        SQL = SQL + "              I.Quantidade, " + Chr(13)
                        SQL = SQL + "              I.Total AS Total, " + Chr(13)
                        SQL = SQL + "              DECODE(I.Aliquota, 0, 0, I.Total) AS BaseIcms, " + Chr(13)
                        SQL = SQL + "              I.Aliquota, " + Chr(13)
                        SQL = SQL + "              I.Cst, " + Chr(13)
                        SQL = SQL + "              I.ValorIcms, " + Chr(13)
                        SQL = SQL + "              'V' AS Opcao " + Chr(13)
                        SQL = SQL + "          FROM LivEcf            L, " + Chr(13)
                        SQL = SQL + "               VendaEcf          C, " + Chr(13)
                        SQL = SQL + "               VendaEcfCupomItem I, " + Chr(13)
                        SQL = SQL + "               CadProduto        P " + Chr(13)
                        SQL = SQL + "         WHERE C.Ecf = L.Ecf " + Chr(13)
                        SQL = SQL + "           AND I.Registro = C.Registro " + Chr(13)
                        SQL = SQL + "           AND I.Produto = P.Codigo " + Chr(13)
                        SQL = SQL + "           AND L.Empresa = C.Empresa " + Chr(13)
                        SQL = SQL + "           AND C.Registro = " + TblConsVendaEcf("Registro") + Chr(13)
                        SQL = SQL + "           AND I.Total > 0 " + Chr(13)
                        SQL = SQL + "        UNION " + Chr(13)
                        SQL = SQL + "        SELECT '60I' AS Tipo, " + Chr(13)
                        SQL = SQL + "               C.Data AS Data, " + Chr(13)
                        SQL = SQL + "               SUBSTR(L.Serial, 1, 20) AS Serial, " + Chr(13)
                        SQL = SQL + "               " + MSqlStr(TipoModelo) + " AS Modelo, " + Chr(13)
                        SQL = SQL + "               I.Cupom, " + Chr(13)
                        SQL = SQL + "               I.Sequencia, " + Chr(13)
                        SQL = SQL + "               P.Codigo Produto, " + Chr(13)
                        SQL = SQL + "               I.QuantCancel, " + Chr(13)
                        SQL = SQL + "               I.Cancelados AS Total, " + Chr(13)
                        SQL = SQL + "               DECODE(I.Aliquota, 0, 0, I.Total) AS BaseIcms, " + Chr(13)
                        SQL = SQL + "               I.Aliquota, " + Chr(13)
                        SQL = SQL + "               I.Cst, " + Chr(13)
                        SQL = SQL + "               I.ValorIcms, " + Chr(13)
                        SQL = SQL + "               'C' AS Opcao " + Chr(13)
                        SQL = SQL + "          FROM LivEcf            L, " + Chr(13)
                        SQL = SQL + "               VendaEcf          C, " + Chr(13)
                        SQL = SQL + "               VendaEcfCupomItem I, " + Chr(13)
                        SQL = SQL + "               CadProduto        P " + Chr(13)
                        SQL = SQL + "         WHERE C.Ecf = L.Ecf " + Chr(13)
                        SQL = SQL + "           AND I.Registro = C.Registro " + Chr(13)
                        SQL = SQL + "           AND I.Produto = P.Codigo " + Chr(13)
                        SQL = SQL + "           AND L.Empresa = C.Empresa" + Chr(13)
                        SQL = SQL + "           AND C.Registro = " + TblConsVendaEcf("Registro") + Chr(13)
                        SQL = SQL + "           AND I.Cancelados > 0 " + Chr(13)
                        SQL = SQL + "           AND I.QuantCancel > 0) " + Chr(13)
                        SQL = SQL + " ORDER BY Cupom, " + Chr(13)
                        SQL = SQL + "          Sequencia" + Chr(13)
                        Set TblCons60I = AbreTabela.SqlSELECT(SQL)
                        '********************************************************************************************************
                        Termometro2.Value = 0
                        Termometro2.Min = 0
                        Termometro2.Max = PSqlCount(SQL)
                        Termometro2.Visible = True
                        '********************************************************************************************************
                        While Not TblCons60I.EOF
                            '****************************************************************************************************
                            Termometro2.Value = Termometro2.Value + 1: DoEvents
                            '****************************************************************************************************
                            Print #60, TblCons60I("Tipo");
                            Print #60, Format(TblCons60I("Data"), "YYYYMMDD");
                            Print #60, Left(TblCons60I("Serial") + Space(20), 20);
                            Print #60, TblCons60I("Modelo");
                            Print #60, MFormat(TblCons60I("Cupom"), "######");
                            Print #60, Right(TblCons60I("Sequencia"), 3);
                            Print #60, Left(MCod(TblCons60I("Produto"), "P") + Space(14), 14);
                            Print #60, MFormat(TblCons60I("Quantidade") * 1000, "#############");
                            Print #60, MFormat(TblCons60I("Total") * 100, "#############");
                            'VALORES DESCONTADOS NÃO VAI, POIS VAI O VALOR LIQUIDO OU SEJA SEM O DESCONTO
                            Print #60, MFormat(TblCons60I("BaseIcms") * 100, "############");
                            If TblCons60I("Opcao") = "C" Then
                                Print #60, "CANC";
                            ElseIf TblCons60I("Aliquota") <> 0 Then
                                Print #60, MFormat(TblCons60I("Aliquota") * 100, "####");
                            Else
                                If TblCons60I("Cst") = "060" Or TblCons60I("Cst") = "030" Or TblCons60I("Cst") = "070" Then
                                    Print #60, "F   ";
                                End If
                                If TblCons60I("Cst") = "040" Or TblCons60I("Cst") = "090" Then
                                    Print #60, "I   ";
                                End If
                                If TblCons60I("Cst") = "041" Or TblCons60I("Cst") = "050" Then
                                    Print #60, "N   ";
                                End If
                            End If
                            Print #60, MFormat(TblCons60I("ValorIcms") * 100, "############");
                            Print #60, Space(16)
                            Seq60 = Seq60 + 1
                            '********************************************************************************************************************
                            SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                            SQL = SQL + " WHERE Codigo =" + MSqlStr(TblCons60I("Produto"))
                            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                            If TblConsPro.EOF Then
                                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                                PerIpi = 0
                                SQL = SQL + MSqlStr(TblCons60I("Produto")) + ","
                                SQL = SQL + MSqlNum(PerIpi) + ","
                                SQL = SQL + MSqlNum(TblCons60I("Aliquota")) + ","
                                SQL = SQL + MSqlNum(0) + ")"
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsPro = Nothing
                            '********************************************************************************************************************
                            TblCons60I.MoveNext
                        Wend
                    End If
                    TblConsVendaEcf.MoveNext
                Wend
                Set TblConsVendaEcf = Nothing
            End If
            '********************************************************************************************************************
            '************************************* REGISTRO TIPO 60R ************************************************************
            '********************************************************************************************************************
            If ChkArq(64).Value = 1 Then
                SQL = " SELECT '60R' AS Tipo," + Chr(13)
                SQL = SQL + " P.Codigo AS Produto," + Chr(13)
                SQL = SQL + " SUM(I.Quantidade) AS Quantidade," + Chr(13)
                SQL = SQL + " SUM(I.Total) AS Total," + Chr(13)
                SQL = SQL + " DECODE(I.Aliquota,0,0,SUM(I.Total)) AS BaseIcms ," + Chr(13)
                SQL = SQL + " I.Aliquota AS Aliquota," + Chr(13)
                SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms," + Chr(13)
                SQL = SQL + " I.Cst AS Cst" + Chr(13)
                SQL = SQL + " FROM VendaEcfCupomItem I, vendaEcf C, CadProduto P,LivEcf L" + Chr(13)
                SQL = SQL + " WHERE I.Registro = C.Registro" + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   C.Empresa = L.Empresa " + Chr(13)
                SQL = SQL + " AND   C.Ecf = L.Ecf " + Chr(13)
                SQL = SQL + " AND   C.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
                SQL = SQL + " AND   I.Total > " + MSqlNum("0") + Chr(13)
                If ChkSat.Value = 0 Then
                    SQL = SQL + " AND   L.Tipo NOT IN ('59','65')" + Chr(13)
                End If
                SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "C.Empresa") + Chr(13)
                SQL = SQL + "GROUP BY I.Aliquota," + Chr(13)
                SQL = SQL + "P.Codigo," + Chr(13)
                SQL = SQL + "I.Cst"
                Set TblCons60R = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                Termometro2.Value = 0
                Termometro2.Min = 0
                Termometro2.Max = PSqlCount(SQL)
                Termometro2.Visible = True
                '****************************************************************************************************************
                While Not TblCons60R.EOF
                    '************************************************************************************************************
                    Termometro2.Value = Termometro2.Value + 1: DoEvents
                    '************************************************************************************************************
                    Print #60, TblCons60R("Tipo");
                    Print #60, Format(TxtInicial, "MMYYYY");
                    Print #60, Left(MCod(TblCons60R("Produto"), "P") + Space(14), 14);
                    Print #60, MFormat(TblCons60R("Quantidade") * 1000, "#############");
                    Print #60, MFormat(TblCons60R("Total") * 100, "################");
                    Print #60, MFormat(TblCons60R("BaseIcms") * 100, "################");
                    If TblCons60R("Aliquota") <> 0 Then
                        Print #60, MFormat(TblCons60R("Aliquota") * 100, "####");
                    Else
                        If TblCons60R("Cst") = "060" Or TblCons60R("Cst") = "030" Or TblCons60R("Cst") = "070" Then
                            Print #60, "F   ";
                        End If
                        If TblCons60R("Cst") = "040" Or TblCons60R("Cst") = "090" Then
                            Print #60, "I   ";
                        End If
                        If TblCons60R("Cst") = "041" Or TblCons60R("Cst") = "050" Then
                            Print #60, "N   ";
                        End If
                    End If
                    Print #60, Space(54)
                    Seq60 = Seq60 + 1
                    TblCons60R.MoveNext
                Wend
            End If
        End If
    End If
    Close #50
    Close #51
    Close #53
    Close #54
    Close #60
    '****************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 61 61R *********************************************************
    '****************************************************************************************************************************
    If ChkArq(61).Value = 1 Then
        Registro61_61R
    End If
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 70 *************************************************************
    '****************************************************************************************************************************
    If ChkArq(70).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 70      "
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " Registro ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop ," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Aliquota ," + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase ," + Chr(13)
        SQL = SQL + " SUM(IcmsSt) AS IcmsSt ," + Chr(13)
        SQL = SQL + " SUM(IcmsISenTo) AS IcmsISenTo ," + Chr(13)
        SQL = SQL + " SUM(IcmsOutras) AS IcmsOutras ," + Chr(13)
        SQL = SQL + " SUM(IcmsIMpoSTo) AS IcmsIMpoSTo ," + Chr(13)
        SQL = SQL + " SUM(IpiBase) AS IpiBase ," + Chr(13)
        SQL = SQL + " SUM(IpiISenTo) AS IpiISenTo ," + Chr(13)
        SQL = SQL + " SUM(IpiOutras) AS IpiOutras ," + Chr(13)
        SQL = SQL + " SUM(IpiCredito) AS IpiCredito ," + Chr(13)
        SQL = SQL + " SUM(IpiIMpoSTo) AS IpiIMpoSTo " + Chr(13)
        SQL = SQL + " FROM VendaPedidoFiscais, CadTipoMovimento" + Chr(13)
        SQL = SQL + " WHERE VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND   Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + " AND   Registro IN(" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               SELECT Registro FROM VendaPedido, " + TabelaDestinatario + ", CadMunicipio " + Chr(13)
        Else
            SQL = SQL + "               SELECT Registro FROM VendaPedido, " + TabelaDestinatario + ", Cep " + Chr(13)
        End If
        SQL = SQL + "                  " + PLstSel("W", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Destinatario = " + TabelaDestinatario + ".Codigo " + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   " + TabelaDestinatario + ".CodMunicipio = REPLACE(CadMunicipio.Codigo,'-','') " + Chr(13)
            SQL = SQL + "               " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + "               AND   " + TabelaDestinatario + ".Cep = Cep.Codigo" + Chr(13)
            SQL = SQL + "               " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "                   AND   VendaPedido.DataPedido BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "                   AND   VendaPedido.Cfop IN(" + MSqlStr("5352") + "," + MSqlStr("6352") + ")" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " AND   IcmsSt = " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + " GROUP BY Registro, VendaPedidoFiscais.Cfop, VendaPedidoFiscais.Aliquota "
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Me.Caption = "Processando : LENDO REGISTROS TRANSPORTES - CT"
        '************************************************************************************************************************
        Set TblConsVendaPedidoFiscais = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoFiscais.EOF) Then
            TblConsVendaPedidoFiscais.MoveFirst
            While Not (TblConsVendaPedidoFiscais.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT * FROM VendaPedido " + Chr(13)
                SQL = SQL + " WHERE  " + Chr(13)
                SQL = SQL + " Registro =" + MSqlStr(TblConsVendaPedidoFiscais("Registro"))
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM " + TabelaDestinatario + " WHERE Codigo = " + MSqlStr(TblConsVendaPedido("Destinatario"))
                Set TblConsDestinatario = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(Replace(TblConsDestinatario("Cep"), "-", ""))
                Set TblConsDestinatarioCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                '********************************* REGISTRO TIPO 70 *************************************************************
                '****************************************************************************************************************
                Print #70, "70"; ;                                                                                                                    '001/002  TIPO 70
                MascTip = "##############": MascCpo = MStr(TblConsDestinatario("CnpjCpf")): Mascara
                Print #70, MascRet;                                                                                                                   '003/016  CNPJCPF
                If Left(Trim(TblConsDestinatario("IeRg")), 1) <> "P" Then
                    If TblConsDestinatario("FisJur") = "J" And Trim(TblConsDestinatario("IeRg")) <> "ISENTO" Then
                        MascTip = "99999999999999": MascCpo = MStr(Trim(TblConsDestinatario("IeRg"))): Mascara
                        If Left(Trim(TblConsDestinatario("IeRg")), 1) = "0" And Mid(Trim(TblConsDestinatario("IeRg")), 2, 1) <> "0" Then
                            MascRet = "0" + Trim(MascRet)
                        End If
                        If Left(Trim(TblConsDestinatario("IeRg")), 2) = "00" And Mid(Trim(TblConsDestinatario("IeRg")), 3, 1) <> "0" Then
                            MascRet = "00" + Trim(MascRet)
                        End If
                        If Left(Trim(TblConsDestinatario("IeRg")), 3) = "000" Then
                            MascRet = "000" + Trim(MascRet)
                        End If
                        Print #70, Left(Trim(MascRet) + Space(14), 14);                                                                               '017/030  IE
                    Else
                        Print #70, Left("ISENTO" + Space(14), 14);                                                                                    '017/030  IE
                    End If
                Else
                    IeRg = ""
                    For A = 1 To Len(Trim(TblConsDestinatario("IeRg")))
                        If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) = "P" Then
                            IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                        End If
                        If Mid(Trim(TblConsDestinatario("IeRg")), A, 1) >= "0" And Mid(Trim(TblConsDestinatario("IeRg")), A, 1) <= "9" Then IeRg = IeRg + Mid(Trim(TblConsDestinatario("IeRg")), A, 1)
                    Next A
                    Print #70, Left(IeRg + Space(14), 14);                                                                                            '017/030  IE
                End If
                Print #70, Format(TblConsVendaPedido("DataPedido"), "YYYYMMDD");                                                                      '031/038  DATA
                Print #70, TblConsDestinatarioCep("Uf");                                                                                              '039/040  UF
                Print #70, "08";                                                                                                                      '041/042  MODELO
                Print #70, "   ";                                                                                                                     '043/045  SERIE
                Print #70, Right(TblConsVendaPedido("Nota"), 6);                                                                                      '046/051  NOTA
                Print #70, TblConsVendaPedidoFiscais("Cfop");                                                                                         '052/055  CFOP
                VrContabil = TblConsVendaPedidoFiscais("IcmsBase") + TblConsVendaPedidoFiscais("IcmsIsento") + TblConsVendaPedidoFiscais("IcmsOutras") + TblConsVendaPedidoFiscais("IpiCredito")
                MascTip = "#############": MascCpo = VrContabil * 100: Mascara
                Print #70, MascRet;                                                                                                                   '056/068  VALOR TOTAL
                MascTip = "##############": MascCpo = MStr(TblConsVendaPedidoFiscais("IcmsBase") * 100): Mascara
                Print #70, MascRet;                                                                                                                   '069/082  BASE CALCULO
                MascTip = "##############": MascCpo = MStr(TblConsVendaPedidoFiscais("IcmsImposto") * 100): Mascara
                Print #70, MascRet;                                                                                                                   '083/096  VALOR DO ICMS
                MascTip = "##############": MascCpo = MStr(TblConsVendaPedidoFiscais("IcmsIsento") * 100): Mascara
                Print #70, MascRet;                                                                                                                   '097/110  ISENTO NAO TRIBUTADO
                MascTip = "##############": MascCpo = MStr(TblConsVendaPedidoFiscais("IcmsOutras") * 100): Mascara
                Print #70, MascRet;                                                                                                                   '111/124  OUTRAS
                Print #70, "1";                                                                                                                       '125/125  MODALIDADE - 1-CIF/ 2-FOB
                If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                    Print #70, "S"                                                                                                                    '126/126  CANCELADA
                Else
                    Print #70, "N"
                End If
                Seq70 = Seq70 + 1
                '****************************************************************************************************************
                Set TblConsVendaPedido = Nothing
                Set TblConsDestinatario = Nothing
                TblConsVendaPedidoFiscais.MoveNext
            Wend
            Set TblConsVendaPedidoFiscais = Nothing
        End If
    End If
    If ChkArq(74).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 74 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 74      "
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  FROM CadProduto"
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = TblConsProd(0)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsProd = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Codigo,SintegraIpi,SintegraIcm,SintegraReducao FROM CadProduto"
        SQL = SQL + " ORDER BY Codigo "
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                DiaBase = TxtInv
                '****************************************************************************************************************
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                        EstoqueEmpresa = Left(ListaEmpresa.List(A), 2)
                        EstoqueProduto = TblConsProd("Codigo")
                        '************************************************************************************************************
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " I.Produto AS Produto," + Chr(13)
                        SQL = SQL + " SUM(I.Quantidade) AS Quantidade," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS Total" + Chr(13)
                        SQL = SQL + " FROM  LivEstInv L,LivEstInvItem I" + Chr(13)
                        SQL = SQL + " WHERE L.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   L.Empresa = " + MSqlStr(EstoqueEmpresa) + Chr(13)
                        SQL = SQL + " AND   I.Produto = " + MSqlStr(EstoqueProduto) + Chr(13)
                        SQL = SQL + " AND   L.Data = " + MSqlDat(DiaBase)
                        SQL = SQL + " Group by I.Produto"
                        Set TblConsInv = AbreTabela.SqlSELECT(SQL)
                        '************************************************************************************************************
                        Saldo = MVal(TblConsInv("Quantidade"))
                        If MVal(TblConsInv("Quantidade")) > 0 Then
                            SaldoCM = MVal(TblConsInv("Total")) / MVal(TblConsInv("Quantidade"))
                        Else
                            SaldoCM = 0
                        End If
                        SaldoTotal = MVal(TblConsInv("Total"))
                        'Set TblConsInv = Nothing
                        '************************************************************************************************************
                        If MVal(SaldoTotal) > 0 Then
                            Print #74, "74";                                                                                                              '001/002  TIPO 74
                            Print #74, Format(DiaBase, "YYYYMMDD");                                                                                       '003/010  DATA INVENTARIO
                            Print #74, Left(MCod(EstoqueProduto, "P") + Space(14), 14);                                                                   '011/024  CODIGO PRODUTO
                            MascTip = "#############": MascCpo = Saldo * 1000: Mascara
                            Print #74, MascRet;                                                                                                           '025/037  QUANTIDADE
                            MascTip = "#############": MascCpo = SaldoTotal * 100: Mascara
                            Print #74, MascRet;                                                                                                           '038/050  TOTAL
                            Print #74, "1";                                                                                                               '051/051  COD.PROPRIEDADE
                            Print #74, String(14, "0");                                                                                                   '052/065  CNPJ
                            Print #74, Space(14);                                                                                                         '066/079  IE
                            Print #74, Left(TblConsEmpresaCep("Uf") + Space(2), 2);                                                                       '080/081  UF
                            Print #74, Space(45)                                                                                                          '082/126  FILLER
                            '********************************************************************************************************
                            Seq74 = Seq74 + 1
                            SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                            SQL = SQL + " WHERE Codigo =" + MSqlStr(TblConsInv("Produto"))
                            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                            If TblConsPro.EOF Then
                                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                                PerIpi = TblConsProd("SintegraIpi")
                                PerIcms = TblConsProd("SintegraIcm")
                                PerReducao = TblConsProd("SintegraReducao")
                                SQL = SQL + MSqlStr(EstoqueProduto) + ","
                                SQL = SQL + MSqlNum(PerIpi) + ","
                                SQL = SQL + MSqlNum(PerIcms) + ","
                                SQL = SQL + MSqlNum(PerReducao) + ")"
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsPro = Nothing
                            '********************************************************************************************************
                        End If
                    End If
                Next A
                TblConsProd.MoveNext
            Wend
            '********************************************************************************************************************
            Set TblConsPro = Nothing
            '********************************************************************************************************************
        End If
    End If
    If ChkArq(75).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 75 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 75      "
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
        Set TblConsProdItem = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = TblConsProdItem(0)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsProdItem = Nothing
        '************************************************************************************************************************
        SQL = " SELECT *  FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
        SQL = SQL + " ORDER BY Codigo "
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                SQL = " SELECT Codigo,Dip FROM CadProduto WHERE Codigo = " + MSqlStr(TblConsProd("Codigo"))
                Set TblConsDip = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                Print #75, "75"; ;                                                                                                                    '001/002  TIPO 54
                Print #75, Format(TxtInicial, "YYYYMMDD");                                                                                            '003/010  DATA INICIAL
                Print #75, Format(TxtFinal, "YYYYMMDD");                                                                                              '011/018  DATA FINAL
                Print #75, Left(MCod(TblConsProd("Codigo"), "P") + Space(14), 14);                                                                    '019/032  CODIGO PRODUTO
                If Not (IsNull(TblConsDip("Dip"))) Then
                    Print #75, Left(TblConsDip("Dip") + Space(8), 8);                                                                                 '033/040  CODIGO MERCOSUL
                Else
                    Print #75, "00000000";
                End If
                '****************************************************************************************************************
                SQL = " SELECT NomeComplementar AS Nome,Unidade,Situacao,SintegraIpi,SintegraIcm,SintegraReducao FROM CadProduto WHERE Codigo =" + MSqlStr(TblConsProd("Codigo"))
                Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                Print #75, Left(TblConsPro("Nome") + Space(53), 53);                                                                                  '041/093  DESCRICAO PRODUTO
                Print #75, Left(TblConsPro("Unidade") + Space(6), 6);                                                                                 '094/099  UNIDADE
                '****************************************************************************************************************
                Print #75, PFormat(Int(TblConsPro("SintegraIpi")), "#####");                                                                          '100/104  ALIQUOTA IPI
                Print #75, PFormat(Int(TblConsPro("SintegraIcm")) * 100, "####");                                                                     '105/108  ALIQUOTA ICMS
                Print #75, PFormat(Int(TblConsPro("SintegraReducao")), "#####");                                                                      '109/113  REDUCAO ICMS
                BaseCalcSt# = 0
                MascTip = "#############": MascCpo = BaseCalcSt#: Mascara
                Print #75, MascRet                                                                                                                    '114/126  BASE CALC ST
                '****************************************************************************************************************
                Seq75 = Seq75 + 1
                TblConsProd.MoveNext
            Wend
            '********************************************************************************************************************
            Set TblConsPro = Nothing
            '********************************************************************************************************************
        End If
        Set TblConsProdItem = Nothing
    End If
    If ChkArq(85).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 85 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 85      "
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  FROM VendaPedidoExport" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro IN(" + Chr(13)
        SQL = SQL + "             SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "             WHERE  EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "             AND    CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "             AND    Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "             AND    Cfop  NOT IN(" + MSqlStr("1352") + "," + MSqlStr("2352") + ")" + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara
        SQL = SQL + "             AND    DataPedido BETWEEN " + MascRetSql
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara
        SQL = SQL + "             AND "
        SQL = SQL + MascRetSql + Chr(13)
        SQL = SQL + "             " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " AND  Declaracao IS NOT NULL " + Chr(13)
        Set TblConsExp = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = TblConsExp(0)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsExp = Nothing
        '************************************************************************************************************************
        SQL = " SELECT *  FROM VendaPedidoExport" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara
        SQL = SQL + "             AverbacaoDeclaracao BETWEEN " + MascRetSql
        SQL = SQL + "             AND "
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara
        SQL = SQL + MascRetSql + Chr(13)
        SQL = SQL + "             AND " + Chr(13)
        SQL = SQL + " Registro IN(" + Chr(13)
        SQL = SQL + "             SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "             WHERE  " + Chr(13)
        SQL = SQL + "             EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "             AND " + Chr(13)
        SQL = SQL + "             CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "             AND    Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "             AND " + Chr(13)
        SQL = SQL + "             Cfop  NOT IN(" + MSqlStr("1352") + "," + MSqlStr("2352") + ")" + Chr(13)
        SQL = SQL + "             " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Declaracao IS NOT NULL " + Chr(13)
        SQL = SQL + " ORDER BY Registro "
        Set TblConsExp = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsExp.EOF) Then
            TblConsExp.MoveFirst
            While Not (TblConsExp.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                Print #85, "85";                                                                                                                      '001/002  TIPO 85
                Print #85, Left(TblConsExp("Declaracao") + Space(11), 11);                                                                            '003/013  DECLARAÇÃO
                Print #85, Format(TblConsExp("DataDeclaracao"), "YYYYMMDD");                                                                          '014/021  DATA
                Print #85, "1";                                                                                                                       '022/022  AVERBAÇÃO
                Print #85, Left(TblConsExp("RegistroExportacao") + Space(12), 12);                                                                    '023/034  REG.EXPORTACAO
                Print #85, Format(TblConsExp("DataRegistro"), "YYYYMMDD");                                                                            '035/042  DATA REGISTRO
                Print #85, Left(TblConsExp("ConhecimentoEmbarque") + Space(16), 16);                                                                  '043/058  CONH.EMBARQUE
                Print #85, Format(TblConsExp("DataConhecimento"), "YYYYMMDD");                                                                        '059/066  DATA CONHECIMENTO
                Print #85, Left(TblConsExp("TipoConhecimento") + Space(2), 2);                                                                        '067/068  TIPO CONHECIMENTO
                Print #85, Left(TblConsExp("PaisDestino") + Space(4), 4);                                                                             '069/072  PAIS DESTINO
                Print #85, String(8, "0");                                                                                                            '073/080  COMPROVANTE
                Print #85, Format(TblConsExp("AverbacaoDeclaracao"), "YYYYMMDD");                                                                     '081/088  DATA COMPROVANTE
                Print #85, Left(TblConsExp("NotaFiscalExportacao") + Space(6), 6);                                                                    '089/094  NOTA FISCAL EXPORTAÇÃO
                Print #85, Format(TblConsExp("EmissaoNFExportacao"), "YYYYMMDD");                                                                     '095/102  DATA EMISSÃO
                Print #85, Left(TblConsExp("ModeloNFExportacao") + Space(2), 2);                                                                      '103/104  MODELO
                Print #85, Left(TblConsExp("SerieNFExportacao") + Space(3), 3);                                                                       '105/107  SERIE
                Print #85, String(19, " ")                                                                                                            '108/126  BRANCOS
                '****************************************************************************************************************
                Seq85 = Seq85 + 1
                '****************************************************************************************************************
                '********************************* REGISTRO TIPO 86 *************************************************************
                '****************************************************************************************************************
                If ChkArq(86).Value = 1 Then
                    SQL = "SELECT * FROM VendaPedidoItem WHERE Registro = " + MSqlStr(TblConsExp("Registro"))
                    Set TblConsExpPro = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsExpPro.EOF) Then
                        TblConsExpPro.MoveFirst
                        While Not (TblConsExpPro.EOF)
                            '****************************************************************************************************
                            Print #86, "86";                                                                                                          '001/002  TIPO 86
                            Print #86, Left(TblConsExp("RegistroExportacao") + Space(12), 12);                                                        '013/014  REG.EXPORTACAO
                            Print #86, Format(TblConsExp("DataRegistro"), "YYYYMMDD");                                                                '015/022  DATA REGISTRO
                            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
                            Print #86, MascRet;                                                                                                       '023/036  CNPJ
                            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
                            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
                            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
                            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
                            Print #86, Left(Trim(MascRet) + Space(14), 14);                                                                           '037/050  IE
                            Print #86, Left(TblConsEmpresaCep("Uf") + Space(2), 2);                                                                   '051/052  UF
                            Print #86, Left(TblConsExp("NotaFiscalExportacao") + Space(6), 6);                                                        '053/058  NOTA FISCAL EXPORTAÇÃO
                            Print #86, Format(TblConsExp("EmissaoNFExportacao"), "YYYYMMDD");                                                         '059/066  DATA EMISSÃO
                            Print #86, Left(TblConsExp("ModeloNFExportacao") + Space(2), 2);                                                          '067/068  MODELO
                            Print #86, Left(TblConsExp("SerieNFExportacao") + Space(3), 3);                                                           '069/071  SERIE
                            'Print #86, Left(TblConsExpPro("Produto") + Space(14), 14);                                                               '072/085  CODIGO PRODUTO
                            Print #86, Left(MCod(TblConsExpPro("Produto"), "P") + Space(14), 14);                                                     '072/085  CODIGO PRODUTO
                            MascTip = "###########": MascCpo = MStr(TblConsExpPro("Quantidade") * 1000): Mascara
                            Print #86, MascRet;                                                                                                       '086/096  QUANTIDADE
                            MascTip = "############": MascCpo = MStr(TblConsExpPro("Unitario") * 100): Mascara
                            Print #86, MascRet;                                                                                                       '097/108  VALOR UNITARIO
                            MascTip = "############": MascCpo = MStr(TblConsExpPro("Total") * 100): Mascara
                            Print #86, MascRet;                                                                                                       '109/120  VALOR TOTAL
                            Print #86, "0";                                                                                                           '121/121  ZERO
                            Print #86, String(5, " ")                                                                                                 '121/126  BRANCOS
                            '****************************************************************************************************
                            Seq86 = Seq86 + 1
                            '****************************************************************************************************
                            TblConsExpPro.MoveNext
                        Wend
                    End If
                End If
                Set TblConsExpPro = Nothing
                TblConsExp.MoveNext
            Wend
        End If
        Set TblConsExp = Nothing
    End If
    Close
    '****************************************************************************************************************************
    Dim Sort As String
    '****************************************************************************************************************************
    If ChkArq(50).Value = 1 Then
        '************************************************************************************************************************
        Sort64 PastaLinner + "ARQUIVO.050", PastaLinner + "ARQUIVO.T50", "K 1,56 122,125 "
        Open PastaLinner + "ARQUIVO.T50" For Input As #1
        Open PastaLinner + "ARQUIVO.050" For Output As #2
        '************************************************************************************************************************
        Seq50 = 0: WA = "": VrTotal = 0: VrBase = 0: VrIcms = 0: VrIsenta = 0: VrOutras = 0
        '************************************************************************************************************************
        While Not (EOF(1))
            Line Input #1, WW
            If WA = "" Then WA = Left(WW, 56) + Mid(WW, 122, 4): Wz = WW
            If WA <> Left(WW, 56) + Mid(WW, 122, 4) Then
                Print #2, Mid(Wz, 1, 56);
                MascTip = "#############": MascCpo = VrTotal: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrBase: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrIcms: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrIsenta: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrOutras: Mascara: Print #2, MascRet;
                Print #2, Mid(Wz, 122)
                Seq50 = Seq50 + 1
                WA = Left(WW, 56) + Mid(WW, 122, 4): Wz = WW
                VrTotal = 0: VrBase = 0: VrIcms = 0: VrIsenta = 0: VrOutras = 0
            End If
            VrTotal = VrTotal + MVal(Mid(WW, 57, 13))
            VrBase = VrBase + MVal(Mid(WW, 70, 13))
            VrIcms = VrIcms + MVal(Mid(WW, 83, 13))
            VrIsenta = VrIsenta + MVal(Mid(WW, 96, 13))
            VrOutras = VrOutras + MVal(Mid(WW, 109, 13))
        Wend
        If Wz <> "" Then
            Print #2, Mid(Wz, 1, 56);
            MascTip = "#############": MascCpo = VrTotal: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrBase: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrIcms: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrIsenta: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrOutras: Mascara: Print #2, MascRet;
            Print #2, Mid(Wz, 122)
            Seq50 = Seq50 + 1
        End If
        Close #1
        Close #2
        '************************************************************************************************************************
        Kill PastaLinner + "ARQUIVO.T50"
        '************************************************************************************************************************
    End If
    If ChkArq(90).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 90 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 90      "
        '************************************************************************************************************************
        Open PastaLinner + "ARQUIVO.090" For Output As #90
        Seq90 = 1
        If Seq50 > 0 Then Seq90 = Seq90 + 1
        If Seq51 > 0 Then Seq90 = Seq90 + 1
        If Seq53 > 0 Then Seq90 = Seq90 + 1
        If Seq54 > 0 Then Seq90 = Seq90 + 1
        If Seq60 > 0 Then Seq90 = Seq90 + 1
        If Seq61 > 0 Then Seq90 = Seq90 + 1
        If Seq65 > 0 Then Seq90 = Seq90 + 1
        If Seq70 > 0 Then Seq90 = Seq90 + 1
        If Seq74 > 0 Then Seq90 = Seq90 + 1
        If Seq75 > 0 Then Seq90 = Seq90 + 1
        If Seq85 > 0 Then Seq90 = Seq90 + 1
        If Seq86 > 0 Then Seq90 = Seq90 + 1
        If Seq50 > 0 Then
            Print #90, "90";                                                                                                                        '001/002  TIPO 10
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "50";
            Print #90, MFormat(Seq50, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq51 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "51";
            Print #90, MFormat(Seq51, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq53 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "53";
            Print #90, MFormat(Seq53, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq54 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "54";
            Print #90, MFormat(Seq54, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq60 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "60";
            Print #90, MFormat(Seq60, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq61 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "61";
            Print #90, MFormat(Seq61, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq65 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "65";
            Print #90, MFormat(Seq65, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq70 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "70";
            Print #90, MFormat(Seq70, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq74 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "74";
            Print #90, MFormat(Seq74, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq75 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "75";
            Print #90, MFormat(Seq75, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq85 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "85";
            Print #90, MFormat(Seq85, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq86 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                                     '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                         '017/030  IE
            Print #90, "86";
            Print #90, MFormat(Seq86, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        SeqReg! = Seq50 + Seq51 + Seq53 + Seq54 + Seq60 + Seq61 + Seq65 + Seq70 + Seq74 + Seq75 + Seq85 + Seq86 + Seq90 + 2
        Print #90, "90";
        MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
        Print #90, MascRet;                                                                                                                         '003/016  CNPJ
        MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
        If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
        If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
        If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
        Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                             '017/030  IE
        Print #90, "99";
        Print #90, MFormat(SeqReg!, "########");
        Print #90, Space(85);
        Print #90, MFormat(Seq90, "#")
        Close #90
    End If
    Close
    '****************************************************************************************************************************
    SortSaida
    '****************************************************************************************************************************
End Sub
Private Sub Registro60A()
                    SQL = " SELECT DECODE(Produto,'30009-8','30005-5',Produto) AS Produto,MAX(Icms) AS Icms,SUM(Total) AS Total,SUM(BaseIcms) AS BaseIcms" + Chr(13)
                    SQL = SQL + " FROM VendaEcfItem" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
                    SQL = SQL + " GROUP BY DECODE(Produto,'30009-8','30005-5',Produto)" + Chr(13)
                    Set TblConsItem = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    Termometro2.Value = 0
                    Termometro2.Min = 0
                    Termometro2.Max = PSqlCount(SQL)
                    Termometro2.Visible = True
                    '************************************************************************************************************
                    If Not (TblConsItem.EOF) Then
                        TblConsItem.MoveFirst
                        While Not (TblConsItem.EOF)
                            '****************************************************************************************************
                            Termometro2.Value = Termometro2.Value + 1: DoEvents
                            '****************************************************************************************************
                            If TblConsItem("Produto") = "30000-4" Then Tipo = "IS": Aliquota = 0
                            If TblConsItem("Produto") = "30001-2" Then Tipo = "TR": Aliquota = 18
                            If TblConsItem("Produto") = "30002-0" Then Tipo = "TR": Aliquota = 7
                            If TblConsItem("Produto") = "30003-9" Then Tipo = "TR": Aliquota = 12
                            If TblConsItem("Produto") = "30004-7" Then Tipo = "TR": Aliquota = 25
                            If TblConsItem("Produto") = "30005-5" Then Tipo = "ST": Aliquota = 0
                            If TblConsItem("Produto") = "30006-3" Then Tipo = "TR": Aliquota = 2.16
                            If TblConsItem("Produto") = "30007-1" Then Tipo = "TR": Aliquota = 3.1
                            If TblConsItem("Produto") = "30008-0" Then Tipo = "TR": Aliquota = 8.4
                            If TblConsItem("Produto") = "30009-8" Then Tipo = "IS": Aliquota = 0
                            If TblConsItem("Produto") = "30010-1" Then Tipo = "ST": Aliquota = 0
                            If TblConsItem("Produto") = "30011-0" Then Tipo = "TR": Aliquota = 8
                            If TblConsItem("Produto") = "30012-8" Then Tipo = "TR": Aliquota = 13
                            If TblConsItem("Produto") = "30013-6" Then Tipo = "TR": Aliquota = 19
                            If TblConsItem("Produto") = "30014-4" Then Tipo = "TR": Aliquota = 26
                            If TblConsItem("Produto") = "30015-2" Then Tipo = "TR": Aliquota = 3
                            If TblConsItem("Produto") = "30016-0" Then Tipo = "TR": Aliquota = 9
                            If TblConsItem("Produto") = "30017-9" Then Tipo = "TR": Aliquota = 17
                            If TblConsItem("Produto") = "30018-7" Then Tipo = "TR": Aliquota = 27
                            If TblConsItem("Produto") = "30019-0" Then Tipo = "TR": Aliquota = 11
                            If TblConsItem("Produto") = "30019-5" Then Tipo = "TR": Aliquota = 11.9
                            If TblConsItem("Produto") = "30020-9" Then Tipo = "TR": Aliquota = 12.71
                            If TblConsItem("Produto") = "30021-7" Then Tipo = "TR": Aliquota = 7.41
                            If TblConsItem("Produto") = "30022-5" Then Tipo = "TR": Aliquota = 29
                            If TblConsItem("Produto") = "30023-3" Then Tipo = "TR": Aliquota = 35
                            If TblConsItem("Produto") = "30024-1" Then Tipo = "TR": Aliquota = 21
                            If TblConsItem("Produto") = "30025-0" Then Tipo = "TR": Aliquota = 20
                            If TblConsItem("Produto") = "30026-8" Then Tipo = "TR": Aliquota = 5.6
                            If TblConsItem("Produto") = "30027-6" Then Tipo = "TR": Aliquota = 14
                            If TblConsItem("Produto") = "30028-4" Then Tipo = "TR": Aliquota = 38
                            If TblConsItem("Produto") = "30029-9" Then Tipo = "TR": Aliquota = 18.9
                            If TblConsItem("Produto") = "30030-6" Then Tipo = "TR": Aliquota = 3.6
                            If TblConsItem("Produto") = "30031-4" Then Tipo = "TR": Aliquota = 3.2
                            If TblConsItem("Produto") = "30032-2" Then Tipo = "TR": Aliquota = 37
                            If TblConsItem("Produto") = "30033-0" Then Tipo = "TR": Aliquota = 23
                            If TblConsItem("Produto") = "30034-9" Then Tipo = "NT": Aliquota = 0
                            If TblConsItem("Produto") = "30035-7" Then Tipo = "TR": Aliquota = 4.5
                            If TblConsItem("Produto") = "30036-5" Then Tipo = "TR": Aliquota = 17.5
                            If TblConsItem("Produto") = "30037-3" Then Tipo = "TR": Aliquota = 41
                            If TblConsItem("Produto") = "30038-1" Then Tipo = "TR": Aliquota = 5
                            If TblConsItem("Produto") = "30039-0" Then Tipo = "TR": Aliquota = 8.8
                            If TblConsItem("Produto") = "30040-3" Then Tipo = "TR": Aliquota = 4
                            If TblConsItem("Produto") = "30041-1" Then Tipo = "TR": Aliquota = 39
                            If TblConsItem("Produto") = "30042-0" Then Tipo = "TR": Aliquota = 10.8
                            If TblConsItem("Produto") = "30043-8" Then Tipo = "TR": Aliquota = 10
                            If TblConsItem("Produto") = "30044-6" Then Tipo = "TR": Aliquota = 12.6
                            If TblConsItem("Produto") = "30045-4" Then Tipo = "TR": Aliquota = 4.14
                            If TblConsItem("Produto") = "30046-2" Then Tipo = "TR": Aliquota = 4.7
                            If TblConsItem("Produto") = "30047-0" Then Tipo = "TR": Aliquota = 9.4
                            If TblConsItem("Produto") = "30048-9" Then Tipo = "TR": Aliquota = 13.3
                            If TblConsItem("Produto") = "30049-7" Then Tipo = "TR": Aliquota = 19.5
                            If TblConsItem("Produto") = "30050-0" Then Tipo = "TR": Aliquota = 5.5
                            If TblConsItem("Produto") = "30051-9" Then Tipo = "TR": Aliquota = 4.2
                            If TblConsItem("Produto") = "30052-7" Then Tipo = "TR": Aliquota = 11.2
                            If TblConsItem("Produto") = "30053-5" Then Tipo = "TR": Aliquota = 3.69
                            If TblConsItem("Produto") = "30054-3" Then Tipo = "TR": Aliquota = 9.14
                            If TblConsItem("Produto") = "30055-1" Then Tipo = "TR": Aliquota = 0.95
                            If TblConsItem("Produto") = "30056-0" Then Tipo = "TR": Aliquota = 2.72
                            If TblConsItem("Produto") = "30057-8" Then Tipo = "TR": Aliquota = 3.68
                            If TblConsItem("Produto") = "30058-6" Then Tipo = "TR": Aliquota = 10.5
                            If TblConsItem("Produto") = "30059-4" Then Tipo = "TR": Aliquota = 3.74
                            If TblConsItem("Produto") = "30060-8" Then Tipo = "TR": Aliquota = 3.87
                            If TblConsItem("Produto") = "30061-6" Then Tipo = "TR": Aliquota = 2.62
                            If TblConsItem("Produto") = "30062-4" Then Tipo = "TR": Aliquota = 4.01
                            If TblConsItem("Produto") = "30063-2" Then Tipo = "TR": Aliquota = 2#
                            If TblConsItem("Produto") = "30064-0" Then Tipo = "TR": Aliquota = 4.4
                            If TblConsItem("Produto") = "30065-9" Then Tipo = "TR": Aliquota = 31
                            If TblConsItem("Produto") = "30066-7" Then Tipo = "TR": Aliquota = 30.76
                            If TblConsItem("Produto") = "30067-5" Then Tipo = "TR": Aliquota = 13.33
                            If TblConsItem("Produto") = "30068-3" Then Tipo = "TR": Aliquota = 25.62
                            If TblConsItem("Produto") = "30069-1" Then Tipo = "TR": Aliquota = 11.7
                            If TblConsItem("Produto") = "30070-5" Then Tipo = "TR": Aliquota = 1.43
                            If TblConsItem("Produto") = "30071-3" Then Tipo = "TR": Aliquota = 30
                            If TblConsItem("Produto") = "30072-1" Then Tipo = "TR": Aliquota = 4.51
                            If TblConsItem("Produto") = "30073-0" Then Tipo = "TR": Aliquota = 3.98
                            If TblConsItem("Produto") = "30074-8" Then Tipo = "TR": Aliquota = 20.5
                            If TblConsItem("Produto") = "30075-6" Then Tipo = "TR": Aliquota = 15#
                            '****************************************************************************************************
                            '****************************************************************************************************
                            Print #60, "60";                                                                                                             '001/002  TIPO 60
                            Print #60, "A";                                                                                                              '003/003  SUBTIPO
                            Print #60, Format(TblConsVendaEcf("Data"), "YYYYMMDD");                                                                      '004/011  DATA
                            Print #60, Serial;                                                                                                           '012/031  SERIAL
                            If Tipo = "TR" Then Print #60, MFormat(Aliquota * 100, "####");                                                              '032/035  SIT./ALIQUOTA
                            If Tipo = "ST" Then Print #60, "F   ";                                                                                       '032/035  SIT./ALIQUOTA
                            If Tipo = "IS" Then Print #60, "I   ";                                                                                       '032/035  SIT./ALIQUOTA
'                           If IntegracaoTerceiros = False Then
                               Print #60, MFormat(TblConsItem("Total") * 100, "############");                                                           '036/047  VALOR TOTAL
'                           Else
'                               Print #60, MFormat(TblConsItem("BaseIcms") * 100, "############");                                                       '036/047  VALOR TOTAL
'                           End If
                            Print #60, Space(79)                                                                                                         '048/126  BRANCOS
                            '****************************************************************************************************
                            Seq60 = Seq60 + 1
                            '****************************************************************************************************
                            TblConsItem.MoveNext
                        Wend
                        Set TblConsItem = Nothing
                    End If
End Sub
Private Sub Registro61_61R()
    If ChkArq(65).Value = 1 Then
        SQL = "SELECT VendaEcf.* " + Chr(13)
        SQL = SQL + " FROM VendaEcf,LivEcf" + Chr(13)
        SQL = SQL + " WHERE VendaEcf.Empresa = LivEcf.Empresa " + Chr(13)
        SQL = SQL + " AND   VendaEcf.Ecf = LivEcf.Ecf " + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
        SQL = SQL + " AND   VendaEcf.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " AND   LivEcf.Tipo IN ('65')" + Chr(13)
        SQL = SQL + " AND   VendaEcf.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + " AND   VendaEcf.GerencialOk IS NULL" + Chr(13)
        SQL = SQL + " ORDER BY VendaEcf.Data,VendaEcf.Ecf"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        While Not TblCons.EOF
            '*********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '*********************************************************************************************************************
            '***************************** REGISTRO 75 ECF ***********************************************************************
            '*********************************************************************************************************************
            If ChkArq(75).Value = 1 And (ChkArq(61).Value = 1 Or ChkArq(65).Value = 1) Then
                SQL = "SELECT * FROM VendaEcfCupomItem " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
                SQL = SQL + " AND   Produto NOT IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro)" + Chr(13)
                SQL = SQL + " AND   Total > " + MSqlNum(0) + Chr(13)
                Set TblCons75 = AbreTabela.SqlSELECT(SQL)
                '********************************************************************************************************
                Termometro2.Value = 0
                Termometro2.Min = 0
                Termometro2.Max = PSqlCount(SQL)
                Termometro2.Visible = True
                '********************************************************************************************************
                While Not TblCons75.EOF
                    '****************************************************************************************************
                    Termometro2.Value = Termometro2.Value + 1: DoEvents
                    '****************************************************************************************************
                    SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                    SQL = SQL + " WHERE Codigo =" + MSqlStr(TblCons75("Produto"))
                    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                    If TblConsPro.EOF Then
                        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                        PerIpi = 0
                        SQL = SQL + MSqlStr(TblCons75("Produto")) + ","
                        SQL = SQL + MSqlNum(PerIpi) + ","
                        SQL = SQL + MSqlNum(TblCons75("Aliquota")) + ","
                        SQL = SQL + MSqlNum(0) + ")"
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsPro = Nothing
                    TblCons75.MoveNext
                Wend
                Set TblCons75 = Nothing
            End If
            '*********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*********************************************************************************************************************
    If ChkArq(61).Value = 1 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " '61'   AS Tipo," + Chr(13)
        SQL = SQL + " V.Empresa," + Chr(13)
        SQL = SQL + " V.Ecf  AS Ecf," + Chr(13)
        SQL = SQL + " V.Data AS Data ," + Chr(13)
        SQL = SQL + " '65'   AS Modelo," + Chr(13)
        SQL = SQL + " 'U  '    AS Serie," + Chr(13)
        SQL = SQL + " '  '   AS SubSerie," + Chr(13)
        SQL = SQL + " MIN(I.Cupom) AS Inicial," + Chr(13)
        SQL = SQL + " MAX(I.Cupom) AS Final," + Chr(13)
        SQL = SQL + " SUM(I.Total) AS Total," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
        SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms," + Chr(13)
        SQL = SQL + " SUM(" + Chr(13)
        SQL = SQL + "     CASE WHEN L.Tipo = 'IS'" + Chr(13)
        SQL = SQL + "         THEN I.Total" + Chr(13)
        SQL = SQL + "         ELSE 0" + Chr(13)
        SQL = SQL + "     END" + Chr(13)
        SQL = SQL + "     )            AS ValorIsenta," + Chr(13)
        SQL = SQL + " SUM(" + Chr(13)
        SQL = SQL + "     CASE WHEN L.Tipo IN ('OU','ST')" + Chr(13)
        SQL = SQL + "         THEN I.Total" + Chr(13)
        SQL = SQL + "         ELSE 0" + Chr(13)
        SQL = SQL + "     END" + Chr(13)
        SQL = SQL + "     )            AS ValorOutras," + Chr(13)
        SQL = SQL + " I.Aliquota       AS Aliquota" + Chr(13)
        SQL = SQL + " FROM VendaEcf V,VendaEcfCupomItem I,livstributaria L" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Cst = L.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " AND   I.Total > 0" + Chr(13)
        SQL = SQL + " AND SUBSTR(I.Chave_Acesso, 21, 2) = '65'" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Empresa," + Chr(13)
        SQL = SQL + " V.Ecf," + Chr(13)
        SQL = SQL + " V.Data," + Chr(13)
        SQL = SQL + " I.Aliquota" + Chr(13)
        Set TblCons61 = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        Termometro2.Value = 0
        Termometro2.Min = 0
        Termometro2.Max = PSqlCount(SQL)
        Termometro2.Visible = True
        '*************************************************************************************************************************
        While Not TblCons61.EOF
            '*********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '*********************************************************************************************************************
            Print #61, TblCons61("Tipo");
            Print #61, Space(14);
            Print #61, Space(14);
            Print #61, Format(TblCons61("Data"), "YYYYMMDD");
            Print #61, TblCons61("Modelo");
            Print #61, MLeftSt(TblCons61("Serie"), 3);
            Print #61, MLeftSt(TblCons61("SubSerie"), 2);
            Print #61, TblCons61("Inicial");
            Print #61, TblCons61("Final");
            Print #61, MFormat(TblCons61("Total") * 100, "#############");
            Print #61, MFormat(TblCons61("BaseIcms") * 100, "#############");
            Print #61, MFormat(TblCons61("ValorIcms") * 100, "############");
            Print #61, MFormat(TblCons61("ValorIsenta") * 100, "#############");
            Print #61, MFormat(TblCons61("ValorOutras") * 100, "#############");
            Print #61, MFormat(TblCons61("Aliquota") * 100, "####");
            Print #61, Space(1)
            Seq61 = Seq61 + 1
            TblCons61.MoveNext
        Wend
    End If
    '*****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 61R *************************************************************
    '*****************************************************************************************************************************
    If ChkArq(65).Value = 1 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " '61R'  AS Tipo," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Empresa," + Chr(13)
        SQL = SQL + " V.Ecf  AS Ecf," + Chr(13)
        SQL = SQL + " TO_CHAR(V.Data,'MMRRRR') AS Data ," + Chr(13)
        SQL = SQL + " I.Produto AS Produto," + Chr(13)
        SQL = SQL + " SUM(I.Quantidade) AS Quantidade," + Chr(13)
        SQL = SQL + " SUM(I.Total) AS Total," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
        SQL = SQL + " I.Aliquota       AS Aliquota" + Chr(13)
        SQL = SQL + " FROM VendaEcf V,VendaEcfCupomItem I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " AND   I.Total > 0" + Chr(13)
        SQL = SQL + " AND SUBSTR(I.Chave_Acesso, 21, 2) = '65'" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " v.Empresa," + Chr(13)
        SQL = SQL + " v.ECF," + Chr(13)
        SQL = SQL + " TO_CHAR(V.Data,'MMRRRR')," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " I.Aliquota" + Chr(13)
        Set TblCons61R = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        Termometro2.Value = 0
        Termometro2.Min = 0
        Termometro2.Max = PSqlCount(SQL)
        Termometro2.Visible = True
        '*************************************************************************************************************************
        While Not TblCons61R.EOF
            '*********************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '*********************************************************************************************************************
            Print #65, TblCons61R("Tipo");
            Print #65, TblCons61R("Data");
            Print #65, Left(MCod(TblCons61R("Produto"), "P") + Space(14), 14);
            Print #65, MFormat(TblCons61R("Quantidade") * 1000, "#############");
            Print #65, MFormat(TblCons61R("Total") * 100, "################");
            Print #65, MFormat(TblCons61R("BaseIcms") * 100, "################");
            Print #65, MFormat(TblCons61R("Aliquota") * 100, "####");
            Print #65, Space(54)
            Seq65 = Seq65 + 1
            '*********************************************************************************************************************
            TblCons61R.MoveNext
        Wend
    End If
    Set TblCons61R = Nothing
    Close #61
    Close #65
End Sub
Private Sub SortSaida()
    '****************************************************************************************************************************
    Termometro.Visible = True = False
    '****************************************************************************************************************************
    If Seq50 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 50"
        Sort64 PastaLinner + "ARQUIVO.050", PastaLinner + "ARQUIVO.050", "K 1,2 31,38 46,51"
    End If
    '****************************************************************************************************************************
    If Seq51 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 51"
        Sort64 PastaLinner + "ARQUIVO.051", PastaLinner + "ARQUIVO.051", "K 1,2 31,38"
    End If
    '****************************************************************************************************************************
    If Seq53 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 53"
        Sort64 PastaLinner + "ARQUIVO.053", PastaLinner + "ARQUIVO.053", "K 1,2 31,38"
    End If
    '****************************************************************************************************************************
    If Seq54 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 54"
        Sort64 PastaLinner + "ARQUIVO.054", PastaLinner + "ARQUIVO.054", "K 3,16 19,21 22,27 35,37"
    End If
    '****************************************************************************************************************************
    If Seq61 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 61"
        Sort64 PastaLinner + "ARQUIVO.061", PastaLinner + "ARQUIVO.061", "K 19,32"
    End If
    '****************************************************************************************************************************
    If Seq65 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 65"
        Sort64 PastaLinner + "ARQUIVO.065", PastaLinner + "ARQUIVO.065", "K 19,32"
    End If
    '****************************************************************************************************************************
    If Seq70 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 70"
        Sort64 PastaLinner + "ARQUIVO.070", PastaLinner + "ARQUIVO.070", "K  1,2 31,38"
    End If
    '****************************************************************************************************************************
    If Seq74 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 74"
        Sort64 PastaLinner + "ARQUIVO.074", PastaLinner + "ARQUIVO.074", "K 3,10 11,24"
    End If
    '****************************************************************************************************************************
    If Seq75 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 75"
        Sort64 PastaLinner + "ARQUIVO.075", PastaLinner + "ARQUIVO.075", "K 19,32"
    End If
    '****************************************************************************************************************************
    If Seq85 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 85"
        Sort64 PastaLinner + "ARQUIVO.085", PastaLinner + "ARQUIVO.085", "K 19,32"
    End If
    '****************************************************************************************************************************
    If Seq86 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 86"
        Sort64 PastaLinner + "ARQUIVO.086", PastaLinner + "ARQUIVO.086", "K 19,32"
    End If
    '****************************************************************************************************************************
    If OptSaida.Value = True Then
        ArqSint = UCase(Replace(TxtArquivo, ".", "Sai."))
        Open ArqSint For Output As #1
    End If
    '****************************************************************************************************************************
    For AA = 1 To 15
        If AA = 1 Then Arq = PastaLinner + "ARQUIVO.010"
        If AA = 2 Then Arq = PastaLinner + "ARQUIVO.011"
        If AA = 3 And Seq50 > 0 Then Arq = PastaLinner + "ARQUIVO.050"
        If AA = 4 And Seq51 > 0 Then Arq = PastaLinner + "ARQUIVO.051"
        If AA = 5 And Seq53 > 0 Then Arq = PastaLinner + "ARQUIVO.053"
        If AA = 6 And Seq54 > 0 Then Arq = PastaLinner + "ARQUIVO.054"
        If AA = 7 And Seq60 > 0 Then Arq = PastaLinner + "ARQUIVO.060"
        If AA = 8 And Seq61 > 0 Then Arq = PastaLinner + "ARQUIVO.061"
        If AA = 9 And Seq65 > 0 Then Arq = PastaLinner + "ARQUIVO.065"
        If AA = 10 And Seq70 > 0 Then Arq = PastaLinner + "ARQUIVO.070"
        If AA = 11 And Seq74 > 0 Then Arq = PastaLinner + "ARQUIVO.074"
        If AA = 12 And Seq75 > 0 Then Arq = PastaLinner + "ARQUIVO.075"
        If AA = 13 And Seq85 > 0 Then Arq = PastaLinner + "ARQUIVO.085"
        If AA = 14 And Seq86 > 0 Then Arq = PastaLinner + "ARQUIVO.086"
        If AA = 15 Then Arq = PastaLinner + "ARQUIVO.090"
        If ArquivExiste(Arq) Then
            '********************************************************************************************************************
            Me.Caption = "Processando : GRAVANDO " + Arq
            '********************************************************************************************************************
            Close #99
            Open Arq For Input As #99
            While Not EOF(99)
                Line Input #99, Dados
                If Val(Left(Dados, 2)) > 0 Then
                    If AA <> 6 Then
                        Print #1, Dados
                    End If
                    If AA = 6 Then
                        If ACX <> Mid(Dados, 22, 6) Then
                            Seq = 0
                            ACX = Mid(Dados, 22, 6)
                        End If
                        Seq = Seq + 1
                        Sequ = PFormat(Seq, "###")
                        Print #1, Replace(Dados, "@@@", Sequ)
                    End If
                End If
            Wend
            Close #99
            Kill Arq
        End If
    Next AA
    Close
    Screen.MousePointer = 0
    Me.Caption = Titulo
    RetVal = Shell("NOTEPAD.EXE " + ArqSint, vbMaximizedFocus)
End Sub
Private Sub GeraEntrada()
    Dim Frete As Double
    Dim DespAces As Double
    Dim RegProd As String
    Dim vCFOP As String
    Dim vUltimoReg As String
    '****************************************************************************************************************************
    Seq50 = 0
    Seq51 = 0
    Seq53 = 0
    Seq54 = 0
    Seq70 = 0
    Seq75 = 0
    '****************************************************************************************************************************
    If ChkArq(50).Value = 1 Then Open PastaLinner + "ARQUIVO.050" For Output As #50
    If ChkArq(51).Value = 1 Then Open PastaLinner + "ARQUIVO.051" For Output As #51
    If ChkArq(53).Value = 1 Then Open PastaLinner + "ARQUIVO.053" For Output As #53
    If ChkArq(54).Value = 1 Then Open PastaLinner + "ARQUIVO.054" For Output As #54
    If ChkArq(70).Value = 1 Then Open PastaLinner + "ARQUIVO.070" For Output As #70
    If ChkArq(75).Value = 1 Then Open PastaLinner + "ARQUIVO.075" For Output As #75
    '****************************************************************************************************************************
    Me.Caption = "Processando : LIMPANDO LIVSINTEGRAPRO"
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSintegraPro"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivSintegraPro" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo,SintegraIpi AS Ipi,SintegraIcm AS Icms,SintegraReducao AS Reducao" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProduto" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr("AAAA")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivSintegraPro ON " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    ACC = 0
    If ChkArq(50).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Processando : VERIFICANDO QUANTIDADE DE REGISTROS"
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " Registro ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Cfop ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Aliquota ," + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase ," + Chr(13)
        SQL = SQL + " SUM(IcmsSt) AS IcmsSt ," + Chr(13)
        SQL = SQL + " SUM(IcmsIsento) AS IcmsIsento ," + Chr(13)
        SQL = SQL + " SUM(IcmsOutras) AS IcmsOutras ," + Chr(13)
        SQL = SQL + " SUM(IcmsImposto) AS IcmsImposto ," + Chr(13)
        SQL = SQL + " SUM(IpiBase) AS IpiBase ," + Chr(13)
        SQL = SQL + " SUM(IpiIsento) AS IpiIsento ," + Chr(13)
        SQL = SQL + " SUM(IpiOutras) AS IpiOutras ," + Chr(13)
        SQL = SQL + " SUM(IpiCredito) AS IpiCredito ," + Chr(13)
        SQL = SQL + " SUM(IpiImposto) AS IpiImposto " + Chr(13)
        SQL = SQL + " FROM EstGemsFiscais, CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND   Registro IN(" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "                   SELECT EstGems.Registro  FROM EstGems,EstGemsFiscais,CadFornecedor,Cep,CadTipoMovimento, CadMunicipio " + Chr(13)
        Else
            SQL = SQL + "                   SELECT EstGems.Registro  FROM EstGems,EstGemsFiscais,CadFornecedor,Cep,CadTipoMovimento " + Chr(13)
        End If
        SQL = SQL + "                   WHERE EstGems.Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + "                   AND CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + "                   AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   REPLACE(CadMunicipio.Codigo,'-','') = CadFornecedor.CodMunicipio" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "                   AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + "                   AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + "                   " + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + "                   AND   EstGems.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
       'SQL = SQL + "                   AND   SUBSTR(Estgems.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
        SQL = SQL + "                   AND   EstGemsFiscais.Cfop <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + "                   AND   EstGemsFiscais.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                   AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                   AND   EstGems.DocumentoEspecie NOT IN('CT' , 'CE','RQ','PD')" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " AND   Registro NOT IN (SELECT EstGems.Registro "
        If IntegracaoTerceiros = True Then
            SQL = SQL + "                        FROM EstGems,CadFornecedor,Cep,CadTipoMovimento, CadMunicipio  "
        Else
            SQL = SQL + "                        FROM EstGems,CadFornecedor,Cep,CadTipoMovimento  "
        End If
        SQL = SQL + "                        WHERE Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + "                        AND CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + "                        AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   REPLACE(CadMunicipio.Codigo,'-','') = CadFornecedor.CodMunicipio" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "                        AND   EstGems.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + "                       " + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + "                        AND   EstGems.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                        AND   EstGems.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                        AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                        AND   EstGems.DocumentoEspecie NOT IN('CT' , 'CE','RQ','PD')" + Chr(13)
        SQL = SQL + "                        AND   EstGems.ValorContabil = 0" + Chr(13)
        SQL = SQL + "                        AND   EstGems.BaseIcms = 0" + Chr(13)
        SQL = SQL + "                        AND   EstGems.Icms <> 0" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + " GROUP BY Registro,EstGemsFiscais.Cfop, EstGemsFiscais.Aliquota " + Chr(13)
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " EstGems.Registro ," + Chr(13)
        SQL = SQL + " EstGems.Cfop ," + Chr(13)
        SQL = SQL + " 0 AS Aliquota ," + Chr(13)
        SQL = SQL + " 0 AS IcmsBase ," + Chr(13)
        SQL = SQL + " 0 AS IcmsSt ," + Chr(13)
        SQL = SQL + " 0 AS IcmsIsento ," + Chr(13)
        SQL = SQL + " 0 AS IcmsOutras ," + Chr(13)
        SQL = SQL + " EstGems.Icms AS IcmsImposto ," + Chr(13)
        SQL = SQL + " 0 AS IpiBase ," + Chr(13)
        SQL = SQL + " 0 AS IpiIsento ," + Chr(13)
        SQL = SQL + " 0 AS IpiOutras ," + Chr(13)
        SQL = SQL + " 0 AS IpiCredito ," + Chr(13)
        SQL = SQL + " 0 AS IpiImposto " + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + " FROM EstGems,CadFornecedor,Cep,CadTipoMovimento, CadMunicipio  " + Chr(13)
        Else
            SQL = SQL + " FROM EstGems,CadFornecedor,Cep,CadTipoMovimento  " + Chr(13)
        End If
        SQL = SQL + " WHERE Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + " AND CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   REPLACE(CadMunicipio.Codigo,'-','') = CadFornecedor.CodMunicipio" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + " AND   EstGems.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + " AND   EstGems.Data BETWEEN " + MSqlDat(TxtInicial) + " AND " + MSqlDat(TxtFinal) + Chr(13)
        SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + " AND   EstGems.DocumentoEspecie NOT IN('CT' , 'CE','RQ','PD')" + Chr(13)
       'SQL = SQL + " AND   SUBSTR(EstGems.Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
        SQL = SQL + " AND   EstGems.ValorContabil = 0" + Chr(13)
        SQL = SQL + " AND   EstGems.BaseIcms = 0" + Chr(13)
        SQL = SQL + " AND   EstGems.Icms <> 0"
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Me.Caption = "Processando : LENDO REGISTROS"
        '************************************************************************************************************************
        RegProd = ""
        Set TblConsEstGemsFiscais = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEstGemsFiscais.EOF) Then
            TblConsEstGemsFiscais.MoveFirst
            Ac = ""
            Frete = 0
            DespAces = 0
            RegProd = IIf(IsNull(TblConsEstGemsFiscais("Registro")), "", TblConsEstGemsFiscais("Registro"))
            While Not (TblConsEstGemsFiscais.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT * FROM EstGems " + Chr(13)
                SQL = SQL + " WHERE  " + Chr(13)
                SQL = SQL + " Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro"))
                Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblConsEstgems("DocumentoEmitente"))
                Set TblConsFornecedor = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If SuperusIntegracao = True Then
                    SQL = "SELECT UF FROM CadMunicipio WHERE REPLACE(Codigo,'-','') = " + MSqlStr(TblConsFornecedor("CodMunicipio"))
                Else
                    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(Replace(TblConsFornecedor("Cep"), "-", ""))
                End If
                Set TblConsFornecedorCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                UfOK = False
                If Not TblConsFornecedorCep.EOF Then
                    For A = 0 To ListaUf.ListCount - 1
                        If TblConsFornecedorCep("Uf") = ListaUf.List(A) And ListaUf.Selected(A) = True Then
                            UfOK = True
                            Exit For
                        End If
                    Next A
                End If
                If TblConsEstgems("Cfop") >= "3102" And TblConsEstgems("Cfop") <= "3999" Then
                    UfOK = True
                End If
                '****************************************************************************************************************
                If Ac <> TblConsEstGemsFiscais("Registro") Then
                    '************************************************************************************************************
                    If MVal(TblConsEstgems("PautaFiscal")) <> 0 Then
                        PautaFiscal50 = MVal(TblConsEstgems("PautaFiscal")) - MVal(TblConsEstgems("BaseIcms"))
                        PautaFiscal70 = MVal(TblConsEstgems("PautaFiscal")) - MVal(TblConsEstgems("BaseIcms"))
                    Else
                        PautaFiscal50 = 0
                        PautaFiscal70 = 0
                    End If
                    ComplementoIcms = 0
                    If TblConsEstgems("BaseIcms") = 0 And TblConsEstgems("Icms") <> 0 Then
                        ComplementoIcms = TblConsEstgems("Icms")
                    End If
                    '************************************************************************************************************
                    Ac = TblConsEstGemsFiscais("Registro")
                End If
                '****************************************************************************************************************
                '********************************* REGISTRO TIPO 50 *************************************************************
                '****************************************************************************************************************
                VrTotCalc = TblConsEstGemsFiscais("IcmsBase") + TblConsEstGemsFiscais("IcmsIsento") + TblConsEstGemsFiscais("IcmsOutras") + TblConsEstGemsFiscais("IcmsSt") + TblConsEstGemsFiscais("IpiCredito")
                If UfOK = True And (VrTotCalc <> 0) Or (VrTotCalc = 0 And ComplementoIcms <> 0) Then
                    Print #50, "50";                                                                        '001/002  TIPO 50
                    MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                    Print #50, MascRet;                                                                     '003/016  CNPJCPF
                    If Left(TblConsFornecedor("IeRg"), 1) <> "P" Then
                        If TblConsFornecedor("FisJur") = "J" And Trim(TblConsFornecedor("IeRg")) <> "ISENTO" Then
                            MascTip = "99999999999999": MascCpo = MStr(TblConsFornecedor("IeRg")): Mascara
                            If Left(TblConsFornecedor("IeRg"), 1) = "0" And Mid(TblConsFornecedor("IeRg"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
                            If Left(TblConsFornecedor("IeRg"), 2) = "00" And Mid(TblConsFornecedor("IeRg"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
                            If Left(TblConsFornecedor("IeRg"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
                            Print #50, Left(Trim(MascRet) + Space(14), 14);                                  '017/030  IE
                        Else
                            Print #50, Left("ISENTO" + Space(14), 14);                                       '017/030  IE
                        End If
                    Else
                        IeRg = ""
                        For A = 1 To Len(TblConsFornecedor("IeRg"))
                            If Mid(TblConsFornecedor("IeRg"), A, 1) = "P" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                            If Mid(TblConsFornecedor("IeRg"), A, 1) >= "0" And Mid(TblConsFornecedor("IeRg"), A, 1) <= "9" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                        Next A
                        Print #50, Left(IeRg + Space(14), 14);                                           '017/030  IE
                    End If
                    Print #50, Format(TblConsEstgems("Data"), "YYYYMMDD");                               '031/038  DATA
                    If TblConsEstgems("CFOP") > "3000" Then
                        Print #50, "EX";                                                                 '039/040  UF
                    Else
                        Print #50, TblConsFornecedorCep("Uf");                                           '039/040  UF
                    End If
                    DocEsp = ""
                    If TblConsEstgems("DocumentoEspecie") = "FE" Then
                        DocEsp = "55"
                    Else
                        DocEsp = "01"
                    End If
                    Print #50, DocEsp;                                                                     '041/042  MODELO
                    Serie = ""
                    If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                        If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                            Serie = ""
                        Else
                            Serie = TblConsEstgems("DocumentoSerie")
                        End If
                    End If
                    If MVal(Serie) = 0 Then
                       Serie = ""
                    End If
                    Print #50, Left(Serie + Space(3), 3);                                                 '043/045  SERIE
                    If Not (IsNull(TblConsEstgems("Documento"))) Then
                        Print #50, Right(TblConsEstgems("Documento"), 6);                                 '046/051  NOTA
                    Else
                        Print #50, "  Null";
                    End If
                    Print #50, TblConsEstGemsFiscais("Cfop");                                            '052/055  CFOP
                    If SuperusIntegracao = True Then
                        Print #50, Mid(TblConsEstgems("ProprioTerceiros"), 1, 1);                        '056/056  PROPRIO/TERCEIROS
                    Else
                        Print #50, "T";                                                                  '056/056  TERCEIRO
                    End If
                    '************************************************************************************************************
                    VrContabil = TblConsEstGemsFiscais("IcmsBase") + TblConsEstGemsFiscais("IcmsIsento") + TblConsEstGemsFiscais("IcmsOutras") + TblConsEstGemsFiscais("IcmsSt") + TblConsEstGemsFiscais("IpiCredito")
                    VrContabil = VrContabil - PautaFiscal50
                    VrIcmsBase = TblConsEstGemsFiscais("IcmsBase") - PautaFiscal50
                    PautaFiscal50 = 0
                    '************************************************************************************************************
                    Print #50, PFormat(VrContabil * 100, "#############");                              '057/069  VALOR TOTAL
                    Print #50, PFormat(VrIcmsBase * 100, "#############");                              '070/082  BASE CALCULO
                    Print #50, PFormat(TblConsEstGemsFiscais("IcmsImposto") * 100, "#############");    '083/095  VALOR DO ICMS
                    Print #50, PFormat(TblConsEstGemsFiscais("IcmsIsento") * 100, "#############");     '096/108  ISENTO NAO TRIBUTADO
                    'Print #50, PFormat((TblConsEstGemsFiscais("IcmsOutras") + TblConsEstGemsFiscais("IcmsST")) * 100, "#############");   '109/121  OUTRAS
                    ' DARLAN MUDOU - 30/11/2015
                    Print #50, PFormat((TblConsEstGemsFiscais("IcmsOutras") + TblConsEstGemsFiscais("IcmsSt") + TblConsEstGemsFiscais("IpiCredito")) * 100, "#############");  '109/121  OUTRAS
                    Print #50, PFormat(TblConsEstGemsFiscais("Aliquota") * 100, "####");                '122/125  ALIQUOTA
                    Print #50, "N"
                    Seq50 = Seq50 + 1
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 51 *************************************************************
                    '************************************************************************************************************
                    If ChkArq(51).Value = 1 Then
                        If TblConsEstGemsFiscais("IpiBase") <> 0 Then
                            Print #51, "51";                                                                     '001/002  TIPO 51
                            MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                            Print #51, MascRet;                                                                  '003/016  CNPJCPF
                            If Left(TblConsFornecedor("IeRg"), 1) <> "P" Then
                                If TblConsFornecedor("FisJur") = "J" And Trim(TblConsFornecedor("IeRg")) <> "ISENTO" Then
                                    MascTip = "99999999999999": MascCpo = MStr(TblConsFornecedor("IeRg")): Mascara
                                    If Left(TblConsFornecedor("IeRg"), 1) = "0" And Mid(TblConsFornecedor("IeRg"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
                                    If Left(TblConsFornecedor("IeRg"), 2) = "00" And Mid(TblConsFornecedor("IeRg"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
                                    If Left(TblConsFornecedor("IeRg"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
                                    Print #51, Left(Trim(MascRet) + Space(14), 14);                              '017/030  IE
                                Else
                                    Print #51, Left("ISENTO" + Space(14), 14);                                   '017/030  IE
                                End If
                            Else
                                IeRg = ""
                                For A = 1 To Len(TblConsFornecedor("IeRg"))
                                    If Mid(TblConsFornecedor("IeRg"), A, 1) = "P" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                                    If Mid(TblConsFornecedor("IeRg"), A, 1) >= "0" And Mid(TblConsFornecedor("IeRg"), A, 1) <= "9" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                                Next A
                                Print #51, Left(IeRg + Space(14), 14);                                           '017/030  IE
                            End If
                            Print #51, Format(TblConsEstgems("Data"), "YYYYMMDD");                               '031/038  DATA
                            Print #51, TblConsFornecedorCep("Uf");                                               '039/040  UF
                            Serie = ""
                            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                                If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsEstgems("DocumentoSerie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #51, Left(Serie + Space(3), 3);                                                '041/043  SERIE
                            If Not (IsNull(TblConsEstgems("Documento"))) Then
                                Print #51, Right(TblConsEstgems("Documento"), 6);                                '044/049  NOTA
                            Else
                                Print #51, "      ";
                            End If
                            Print #51, TblConsEstGemsFiscais("Cfop");                                            '050/053  CFOP
                            Print #51, PFormat(TblConsEstGemsFiscais("IpiBase") * 100, "#############");         '054/066  VALOR TOTAL IPI
                            Print #51, PFormat(TblConsEstGemsFiscais("IpiImposto") * 100, "#############");      '067/079  VALOR DO IPI
                            Print #51, PFormat(TblConsEstGemsFiscais("IpiIsento") * 100, "#############");       '080/092  ISENTO NAO TRIBUTADO
                            Print #51, PFormat(TblConsEstGemsFiscais("IpiOutras") * 100, "#############");       '093/105  OUTRAS
                            Print #51, Space(20);                                                                '106/125  ALIQUOTA
                            Print #51, "N"
                            Seq51 = Seq51 + 1
                        End If
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 53 *************************************************************
                    '************************************************************************************************************
                    If ChkArq(53).Value = 1 Then
                        If TblConsEstGemsFiscais("IcmsST") <> 0 And Not (TblConsEstGemsFiscais("Cfop") >= "3000" And TblConsEstGemsFiscais("Cfop") < "3999") Then
                            Print #53, "53";                                                                     '001/002  TIPO 53
                            MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                            Print #53, MascRet;                                                                  '003/016  CNPJCPF
                            If Left(TblConsFornecedor("IeRg"), 1) <> "P" Then
                                If TblConsFornecedor("FisJur") = "J" And Trim(TblConsFornecedor("IeRg")) <> "ISENTO" Then
                                    MascTip = "99999999999999": MascCpo = MStr(TblConsFornecedor("IeRg")): Mascara
                                    If Left(TblConsFornecedor("IeRg"), 1) = "0" And Mid(TblConsFornecedor("IeRg"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
                                    If Left(TblConsFornecedor("IeRg"), 2) = "00" And Mid(TblConsFornecedor("IeRg"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
                                    If Left(TblConsFornecedor("IeRg"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
                                    Print #53, Left(Trim(MascRet) + Space(14), 14);                              '017/030  IE
                                Else
                                    Print #53, Left("ISENTO" + Space(14), 14);                                   '017/030  IE
                                End If
                            Else
                                IeRg = ""
                                For A = 1 To Len(TblConsFornecedor("IeRg"))
                                    If Mid(TblConsFornecedor("IeRg"), A, 1) = "P" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                                    If Mid(TblConsFornecedor("IeRg"), A, 1) >= "0" And Mid(TblConsFornecedor("IeRg"), A, 1) <= "9" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                                Next A
                                Print #53, Left(IeRg + Space(14), 14);                                           '017/030  IE
                            End If
                            Print #53, Format(TblConsEstgems("Data"), "YYYYMMDD");                               '031/038  DATA
                            If (TblConsEstGemsFiscais("Cfop") >= "3000" And TblConsEstGemsFiscais("Cfop") < "3999") Then
                                Print #53, "EX";                                                                 '039/040  UF
                            Else
                                Print #53, TblConsFornecedorCep("Uf");                                           '039/040  UF
                            End If
                            DocEsp = ""
                            If TblConsEstgems("DocumentoEspecie") = "FE" Then
                                DocEsp = "55"
                            Else
                                DocEsp = "01"
                            End If
                            Print #53, DocEsp;                                                                     '041/042  MODELO
                            Serie = ""
                            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                                If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsEstgems("DocumentoSerie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #53, Left(Serie + Space(3), 3);                                                '043/045  SERIE
                            If Not (IsNull(TblConsEstgems("Documento"))) Then
                                Print #53, Right(TblConsEstgems("Documento"), 6);                                '046/051  NOTA
                            Else
                                Print #53, "  Null";
                            End If
                            Print #53, TblConsEstGemsFiscais("Cfop");                                            '052/055  CFOP
                            If SuperusIntegracao = True Then
                                If Mid(TblConsEstgems("RegFiscal"), 1, 1) = "E" Then
                                    Print #53, Mid(TblConsEstgems("ProprioTerceiros"), 1, 1);                    '056/056  PROPRIO/TERCEIROS
                                End If
                            Else
                                Print #53, "T";                                                                  '056/056  TERCEIRO
                            End If
                            ICMSSTREC = 0
                            If IntegracaoTerceiros = True Then
                                SQL = " SELECT Sum(NVL(BaseIcmsST,0)+NVL(BaseIcmsStRec,0)) AS BaseIcmsST ,  " + Chr(13)
                                SQL = SQL + " Sum(NVL(IcmsStRec,0)) AS IcmsStRec " + Chr(13)
                                SQL = SQL + " FROM EstGemsItem" + Chr(13)
                                SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro")) + Chr(13)
                                Set TblConsEstGemsItem = AbreTabela.SqlSELECT(SQL)
                                BaseIcmsSt = MVal(TblConsEstGemsItem("BaseIcmsST"))
                                ICMSSTREC = MVal(TblConsEstGemsItem("IcmsStRec"))
                                Set TblConsEstGemsItem = Nothing
                                Print #53, PFormat(BaseIcmsSt * 100, "#############");                            '057/069  BASE DE CALCULO ST
                            Else
                                If TblConsEstgems("IcmsBaseFonte") <> 0 Then
                                    Print #53, PFormat(TblConsEstgems("IcmsBaseFonte") * 100, "#############");   '057/069  BASE DE CALCULO ST
                                Else
                                    Print #53, PFormat(TblConsEstGemsFiscais("IcmsSt") * 100, "#############");   '057/069  BASE DE CALCULO ST
                                End If
                            End If
                            Print #53, PFormat((TblConsEstGemsFiscais("IcmsSt") + ICMSSTREC) * 100, "#############"); '070/082  ICMS RETIDO
                            Print #53, PFormat(0, "#############");                                              '083/095  DESPESAS ACESSORIAS
                            Print #53, "N";                                                                      '096/096
                            If IntegracaoTerceiros = True Then
                                SQL = " SELECT MAX(CatIcmsSt) AS CatIcmsSt" + Chr(13)
                                SQL = SQL + " FROM EstGemsItem" + Chr(13)
                                SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro")) + Chr(13)
                                Set TblConsEstGemsItem = AbreTabela.SqlSELECT(SQL)
                                CATICMSST = MLeftSt(MNull(TblConsEstGemsItem("CatIcmsSt")), 1)
                                Set TblConsEstGemsItem = Nothing
                                Print #53, CATICMSST;                                                            '097/097  CATICMSST
                                Print #53, Space(29)
                            Else
                                Print #53, Space(30)
                            End If
                            Seq53 = Seq53 + 1
                        End If
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO TIPO 54 *************************************************************
                    '************************************************************************************************************
                    SQL = " SELECT ValorContabil + Desconto - IcmsSt - Ipi AS Total FROM EstGems " + Chr(13)
                    SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro"))
                    Set TblConsEstGemsBase = AbreTabela.SqlSELECT(SQL)
                    Total = TblConsEstGemsBase("Total")
                    Set TblConsEstGemsBase = Nothing
                    '************************************************************************************************************
                    SQL = " SELECT COUNT(*) AS Itens FROM EstGemsItem " + Chr(13)
                    SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro"))
                    Set TblConsEstGemsBase = AbreTabela.SqlSELECT(SQL)
                    Itens = TblConsEstGemsBase("Itens")
                    Set TblConsEstGemsBase = Nothing
                    '************************************************************************************************************
                    SQL = " SELECT * FROM EstGemsItem " + Chr(13)
                    SQL = SQL + " WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro")) + Chr(13)
                    SQL = SQL + " AND   Icms =  " + MSqlNum(TblConsEstGemsFiscais("Aliquota")) + Chr(13)
                    SQL = SQL + " AND CFOP = " + MSqlStr(TblConsEstGemsFiscais("CFOP")) + Chr(13)
                    Set TblConsEstGemsItem = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Not (TblConsEstGemsItem.EOF) Then
                        TblConsEstGemsItem.MoveFirst
                        While Not (TblConsEstGemsItem.EOF)
                            SQL = " SELECT Situacao FROM CadProduto WHERE Codigo =" + MSqlStr(TblConsEstGemsItem("Produto"))
                            Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
                            '****************************************************************************************************
                            Seq = 0
                            SQL = " SELECT lpad(to_number(Sequencia),3,'0') AS Sequencia,Produto FROM EstGemsItem " + Chr(13)
                            SQL = SQL + "WHERE Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro")) + Chr(13)
                            SQL = SQL + "ORDER BY SEQUENCIA,PRODUTO"
                            Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
                            '****************************************************************************************************
                            Print #54, "54";                                                                     '001/002  TIPO 54
                            MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                            Print #54, MascRet;                                                                  '003/016  CNPJCPF
                            DocEsp = ""
                            If TblConsEstgems("DocumentoEspecie") = "FE" Then
                                DocEsp = "55"
                            Else
                                DocEsp = "01"
                            End If
                            Print #54, DocEsp;                                                                   '017/018  MODELO
                            Serie = ""
                            If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                                If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                                    Serie = ""
                                Else
                                    Serie = TblConsEstgems("DocumentoSerie")
                                End If
                            End If
                            If MVal(Serie) = 0 Then
                               Serie = ""
                            End If
                            Print #54, Left(Serie + Space(3), 3);                                                '019/021  SERIE
                            If Not (IsNull(TblConsEstgems("Documento"))) Then
                                Print #54, Right(TblConsEstgems("Documento"), 6);                                '022/027  NOTA
                            Else
                                Print #54, "  Null";
                            End If
                            Print #54, TblConsEstGemsFiscais("Cfop");                                            '028/031  CFOP
                            If Not (IsNull(TblConsEstGemsItem("CST"))) Then
                                Print #54, TblConsEstGemsItem("CST");                                            '032/034  SITUAÇÃO
                            Else
                                Print #54, TblConsProduto("Situacao");                                           '032/034  SITUAÇÃO
                            End If
                            MascTip = "###": MascCpo = Seq: Mascara
                            Print #54, TblConsSeq("Sequencia");                                                  '035/037  SEQUENCIA
                            Print #54, Left(MCod(TblConsEstGemsItem("Produto"), "P") + Space(14), 14);           '038/051  CODIGO PRODUTO
                            MascTip = "###########": MascCpo = MStr(TblConsEstGemsItem("Quantidade") * TblConsEstGemsItem("Embalagem") * 1000): Mascara
                            Print #54, MascRet;                                                                  '052/062  QUANTIDADE
                            '****************************************************************************************************
                            Itens = Itens - 1
                            '****************************************************************************************************
'                            If SuperusIntegracao = True Then
'                                VrBruto = Round((TblConsEstGemsItem("Quantidade") * TblConsEstGemsItem("Embalagem") * TblConsEstGemsItem("Custo")), 2)
'                                Total = Total - VrBruto
'                                If Itens = 0 Then VrBruto = VrBruto + Total
'                                Print #54, MFormat(VrBruto * 100, "############");                                 '063/074  VALOR BRUTO
'                            Else
'                                VrBruto = Round(TblConsEstGemsItem("Total") + TblConsEstGemsItem("ValorSt"), 2)
'                                Total = Total - VrBruto
'                                If Itens = 0 Then VrBruto = VrBruto + Total
'                                Print #54, MFormat(VrBruto * 100, "############");                                 '063/074  VALOR BRUTO
'                            End If
                           '****************************************************************************************************
                           ' Print #54, MFormat(TblConsEstGemsItem("Total") * 100, "############");                 '063/074  VALOR BRUTO
                           ' processo 220081 - Darlan
                             Print #54, MFormat(TblConsEstGemsItem("Quantidade") * TblConsEstGemsItem("Embalagem") * TblConsEstGemsItem("Custo") * 100, "############");                  '063/074  VALOR BRUTO
                            '****************************************************************************************************
                            Print #54, MFormat(TblConsEstGemsItem("Desconto") * 100, "############");              '075/086  DESCONTO
                            Print #54, MFormat(TblConsEstGemsItem("BaseIcms") * 100, "############");              '087/098  BASE ICMS
                            If IntegracaoTerceiros = True Then
                                If Not (IsNull(TblConsEstGemsItem("BaseIcmsSt"))) Or MVal(TblConsEstGemsItem("BaseIcmsSt")) <> 0 Or MVal(TblConsEstGemsItem("BaseIcmsStRec")) <> 0 Then
                                    Print #54, MFormat((MVal(TblConsEstGemsItem("BaseIcmsSt")) + MVal(TblConsEstGemsItem("BaseIcmsStRec"))) * 100, "############"); '099/110  BASE PARA SUBST.TRIB
                                Else
                                    Print #54, MFormat(0, "############");                                        '099/110  BASE PARA SUBST.TRIB
                                End If
                            Else
                                If Not (IsNull(TblConsEstGemsItem("BaseSt"))) Or TblConsEstGemsItem("BaseSt") <> 0 Then
                                    Print #54, MFormat(TblConsEstGemsItem("BaseSt") * 100, "############");      '099/110  BASE PARA SUBST.TRIB
                                Else
                                    Print #54, MFormat(0, "############");                                       '099/110  BASE PARA SUBST.TRIB
                                End If
                            End If
                            Print #54, MFormat(TblConsEstGemsItem("Ipi") * 100, "############");                 '111/122  IPI
                            '****************************************************************************************************
                            Print #54, MFormat(TblConsEstGemsItem("Icms") * 100, "####")                         '123/126  ALIQ.ICMS
                            '****************************************************************************************************
                            Set TblConsProduto = Nothing
                            Seq54 = Seq54 + 1
                            '****************************************************************************************************
                            SQL = " SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro"
                            SQL = SQL + " WHERE  " + Chr(13)
                            SQL = SQL + " Codigo =" + MSqlStr(TblConsEstGemsItem("Produto"))
                            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                            If TblConsPro.EOF Then
                                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivSintegraPro (Codigo,Ipi,Icms,Reducao) VALUES ("
                                If TblConsEstGemsItem("BaseIpi") <> 0 Then
                                    PerIpi = TblConsEstGemsItem("Ipi") / TblConsEstGemsItem("BaseIpi") * 100
                                Else
                                    PerIpi = 0
                                End If
                                SQL = SQL + MSqlStr(TblConsEstGemsItem("Produto")) + ","
                                SQL = SQL + MSqlNum(PerIpi) + ","
                                SQL = SQL + MSqlNum(TblConsEstGemsItem("Icms")) + ","
                                SQL = SQL + MSqlNum(TblConsEstGemsItem("Reducao")) + ")"
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsPro = Nothing
                            '****************************************************************************************************
                            TblConsEstGemsItem.MoveNext
                        Wend
                    End If
                End If
                Set TblConsFornecedor = Nothing
                Set TblConsFornecedorCep = Nothing
                RegProd = IIf(IsNull(TblConsEstGemsFiscais("Registro")), "", TblConsEstGemsFiscais("Registro"))
                vCFOP = IIf(IsNull(TblConsEstGemsFiscais("Cfop")), "", TblConsEstGemsFiscais("Cfop"))
                TblConsEstGemsFiscais.MoveNext
                If TblConsEstGemsFiscais.EOF Then
                    vUltimoReg = ""
                Else
                    vUltimoReg = Trim(IIf(IsNull(TblConsEstGemsFiscais("Registro")), "", TblConsEstGemsFiscais("Registro")))
                End If
                If RegProd <> vUltimoReg Then
                    SQL = " SELECT SUM(DespAces) As DespAces, SUM (SegFrete) As Frete FROM EstGemsItem " + Chr(13)
                    SQL = SQL + " WHERE Registro =" + MSqlStr(RegProd) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    Frete = IIf(IsNull(TblCons("Frete")), 0, TblCons("Frete"))
                    DespAces = IIf(IsNull(TblCons("DespAces")), 0, TblCons("DespAces"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    SQL = " SELECT * FROM EstGems " + Chr(13)
                    SQL = SQL + " WHERE  " + Chr(13)
                    SQL = SQL + " Registro =" + MSqlStr(RegProd)
                    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    SQL = " SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblConsEstgems("DocumentoEmitente"))
                    Set TblConsFornecedor = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Frete <> 0 Then
                        Print #54, "54";                                                                     '001/002  TIPO 54
                        MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                        Print #54, MascRet;                                                                  '003/016  CNPJCPF
                        DocEsp = ""
                        If TblConsEstgems("DocumentoEspecie") = "FE" Then
                            DocEsp = "55"
                        Else
                            DocEsp = "01"
                        End If
                        Print #54, DocEsp;                                                                   '017/018  MODELO
                        Serie = ""
                        If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                            If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                                Serie = ""
                            Else
                                Serie = TblConsEstgems("DocumentoSerie")
                            End If
                        End If
                        If MVal(Serie) = 0 Then
                           Serie = ""
                        End If
                        Print #54, Left(Serie + Space(3), 3);                                                '019/021  SERIE
                        If Not (IsNull(TblConsEstgems("Documento"))) Then
                            Print #54, Right(TblConsEstgems("Documento"), 6);                                '022/027  NOTA
                        Else
                            Print #54, "      ";
                        End If
                        Print #54, Trim(vCFOP);
                        Print #54, Space(3) + "991" + Space(14);
                        Print #54, MFormat(0, "###########");
                        Print #54, MFormat(0, "############");
                        Print #54, MFormat(Frete * 100, "############");
                        Print #54, MFormat(0, "########################################")
                        Seq54 = Seq54 + 1
                    End If
                    If DespAces <> 0 Then
                        Print #54, "54";                                                                     '001/002  TIPO 54
                        MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                        Print #54, MascRet;                                                                  '003/016  CNPJCPF
                        DocEsp = ""
                        If TblConsEstgems("DocumentoEspecie") = "FE" Then
                            DocEsp = "55"
                        Else
                            DocEsp = "01"
                        End If
                        Print #54, DocEsp;                                                                   '017/018  MODELO
                        Serie = ""
                        If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                            If Left(Trim(TblConsEstgems("DocumentoSerie")), 1) < "0" Or Left(Trim(TblConsEstgems("DocumentoSerie")), 1) > "9" Then
                                Serie = ""
                            Else
                                Serie = TblConsEstgems("DocumentoSerie")
                            End If
                        End If
                        If MVal(Serie) = 0 Then
                           Serie = ""
                        End If
                        Print #54, Left(Serie + Space(3), 3);                                                '019/021  SERIE
                        If Not (IsNull(TblConsEstgems("Documento"))) Then
                            Print #54, Right(TblConsEstgems("Documento"), 6);                                 '022/027  NOTA
                        Else
                            Print #54, "  Null";
                        End If
                        Print #54, Trim(vCFOP);                                                              'Alterado para Gravar qualquer CFOP da EstGemsFiscais
                        Print #54, Space(3) + "999" + Space(14);
                        Print #54, MFormat(0, "###########");
                        Print #54, MFormat(0, "############");
                        Print #54, MFormat(DespAces * 100, "############");
                        Print #54, MFormat(0, "########################################")
                        Seq54 = Seq54 + 1
                    End If
                    Set TblConsEstgems = Nothing
                    Set TblConsFornecedor = Nothing
                End If
            Wend
            Set TblConsEstGemsFiscais = Nothing
        End If
    End If
    Close #50
    Close #51
    Close #53
    Close #54
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 70 *************************************************************
    '****************************************************************************************************************************
    If ChkArq(70).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 70      "
        '************************************************************************************************************************
        SQL = "SELECT Count(*) FROM ("
        SQL = SQL + " SELECT "
        SQL = SQL + " Registro ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Cfop ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Aliquota ," + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase ," + Chr(13)
        SQL = SQL + " SUM(IcmsST) AS IcmsST ," + Chr(13)
        SQL = SQL + " SUM(IcmsIsento) AS IcmsIsento ," + Chr(13)
        SQL = SQL + " SUM(IcmsOutras) AS IcmsOutras ," + Chr(13)
        SQL = SQL + " SUM(IcmsImposto) AS IcmsImposto ," + Chr(13)
        SQL = SQL + " SUM(IpiBase) AS IpiBase ," + Chr(13)
        SQL = SQL + " SUM(IpiIsento) AS IpiIsento ," + Chr(13)
        SQL = SQL + " SUM(IpiOutras) AS IpiOutras ," + Chr(13)
        SQL = SQL + " SUM(IpiCredito) AS IpiCredito ," + Chr(13)
        SQL = SQL + " SUM(IpiImposto) AS IpiImposto " + Chr(13)
        SQL = SQL + " FROM EstGemsFiscais, CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Registro IN(" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "             SELECT Registro FROM EstGems, CadFornecedor, CadMunicipio " + Chr(13)
        Else
            SQL = SQL + "             SELECT Registro FROM EstGems, CadFornecedor, Cep " + Chr(13)
        End If
        SQL = SQL + "             WHERE  " + Chr(13)
        SQL = SQL + "             CFOP <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   REPLACE(CadMunicipio.Codigo,'-','') = CadFornecedor.CodMunicipio" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "             AND " + Chr(13)
        SQL = SQL + "             DocumentoEspecie IN ('CT' , 'CE') " + Chr(13)
        SQL = SQL + "             AND " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara
        SQL = SQL + "             Data BETWEEN " + MascRetSql
        SQL = SQL + "             AND "
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara
        SQL = SQL + MascRetSql + Chr(13)
        SQL = SQL + "             " + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + "           )" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " IcmsSt = " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " EstGemsFiscais.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + " GROUP BY Registro, EstGemsFiscais.Cfop, EstGemsFiscais.Aliquota " + Chr(13)
        SQL = SQL + " )"
        Set TblConsEstGemsFiscais = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = TblConsEstGemsFiscais(0)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsEstGemsFiscais = Nothing
        '************************************************************************************************************************
        SQL = "SELECT "
        SQL = SQL + " Registro ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Cfop ," + Chr(13)
        SQL = SQL + " EstGemsFiscais.Aliquota ," + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase ," + Chr(13)
        SQL = SQL + " SUM(IcmsST) AS IcmsST ," + Chr(13)
        SQL = SQL + " SUM(IcmsIsento) AS IcmsIsento ," + Chr(13)
        SQL = SQL + " SUM(IcmsOutras) AS IcmsOutras ," + Chr(13)
        SQL = SQL + " SUM(IcmsImposto) AS IcmsImposto ," + Chr(13)
        SQL = SQL + " SUM(IpiBase) AS IpiBase ," + Chr(13)
        SQL = SQL + " SUM(IpiIsento) AS IpiIsento ," + Chr(13)
        SQL = SQL + " SUM(IpiOutras) AS IpiOutras ," + Chr(13)
        SQL = SQL + " SUM(IpiCredito) AS IpiCredito ," + Chr(13)
        SQL = SQL + " SUM(IpiImposto) AS IpiImposto " + Chr(13)
        SQL = SQL + " FROM EstGemsFiscais, CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosICMS=" + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " Registro BETWEEN" + MSqlStr(TxtRegInicial) + " AND " + MSqlStr(TxtRegFinal) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Registro IN(" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "             SELECT Registro FROM EstGems, CadFornecedor, CadMunicipio " + Chr(13)
        Else
            SQL = SQL + "             SELECT Registro FROM EstGems, CadFornecedor, Cep " + Chr(13)
        End If
        SQL = SQL + "             WHERE  " + Chr(13)
        SQL = SQL + "             CFOP <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        If IntegracaoTerceiros = True Then
            SQL = SQL + "               AND   REPLACE(CadMunicipio.Codigo,'-','') = CadFornecedor.CodMunicipio" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "CadMunicipio.UF") + Chr(13)
        Else
            SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
            SQL = SQL + "                   " + PLstSel("A", ListaUf, 2, "L", True, "Cep.UF") + Chr(13)
        End If
        SQL = SQL + "             AND " + Chr(13)
        SQL = SQL + "             DocumentoEspecie  IN ('CT' , 'CE') " + Chr(13)
        SQL = SQL + "             AND " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara
        SQL = SQL + "             Data BETWEEN " + MascRetSql
        SQL = SQL + "             AND "
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara
        SQL = SQL + MascRetSql + Chr(13)
        SQL = SQL + "             " + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
        SQL = SQL + "           )" + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " IcmsSt = " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND  " + Chr(13)
        SQL = SQL + " EstGemsFiscais.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + " GROUP BY Registro, EstGemsFiscais.Cfop, EstGemsFiscais.Aliquota "
        Set TblConsEstGemsFiscais = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEstGemsFiscais.EOF) Then
            TblConsEstGemsFiscais.MoveFirst
            While Not (TblConsEstGemsFiscais.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT * FROM EstGems " + Chr(13)
                SQL = SQL + " WHERE  " + Chr(13)
                SQL = SQL + " Registro =" + MSqlStr(TblConsEstGemsFiscais("Registro"))
                Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblConsEstgems("DocumentoEmitente"))
                Set TblConsFornecedor = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(Replace(TblConsFornecedor("Cep"), "-", ""))
                Set TblConsFornecedorCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                '********************************* REGISTRO TIPO 70 *************************************************************
                '****************************************************************************************************************
                Print #70, "70";                                                                    '001/002  TIPO 70
                MascTip = "##############": MascCpo = MStr(TblConsFornecedor("CnpjCpf")): Mascara
                Print #70, MascRet;                                                                  '003/016  CNPJCPF
                If Left(TblConsFornecedor("IeRg"), 1) <> "P" Then
                    If TblConsFornecedor("FisJur") = "J" And Trim(TblConsFornecedor("IeRg")) <> "ISENTO" Then
                        MascTip = "99999999999999": MascCpo = MStr(TblConsFornecedor("IeRg")): Mascara
                        If Left(TblConsFornecedor("IeRg"), 1) = "0" And Mid(TblConsFornecedor("IeRg"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
                        If Left(TblConsFornecedor("IeRg"), 2) = "00" And Mid(TblConsFornecedor("IeRg"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
                        If Left(TblConsFornecedor("IeRg"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
                        Print #70, Left(Trim(MascRet) + Space(14), 14);                                  '017/030  IE
                    Else
                        Print #70, Left("ISENTO" + Space(14), 14);                                       '017/030  IE
                    End If
                Else
                    IeRg = ""
                    For A = 1 To Len(TblConsFornecedor("IeRg"))
                        If Mid(TblConsFornecedor("IeRg"), A, 1) = "P" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                        If Mid(TblConsFornecedor("IeRg"), A, 1) >= "0" And Mid(TblConsFornecedor("IeRg"), A, 1) <= "9" Then IeRg = IeRg + Mid(TblConsFornecedor("IeRg"), A, 1)
                    Next A
                    Print #70, Left(IeRg + Space(14), 14);                                           '017/030  IE
                End If
                Print #70, Format(TblConsEstgems("Data"), "YYYYMMDD");                               '031/038  DATA
                Print #70, TblConsFornecedorCep("Uf");                                               '039/040  UF
                Print #70, "08";                                                                     '041/042  MODELO
                Print #70, "   ";                                                                    '043/045  SERIE
                If Not (IsNull(TblConsEstgems("Documento"))) Then
                    Print #70, Right(TblConsEstgems("Documento"), 6);                                '046/051  NOTA
                Else
                    Print #70, "  Null";
                End If
                Print #70, TblConsEstGemsFiscais("Cfop");                                            '052/055  CFOP
                '****************************************************************************************************************
                VrContabil = TblConsEstGemsFiscais("IcmsBase") + TblConsEstGemsFiscais("IcmsIsento") + TblConsEstGemsFiscais("IcmsOutras") + TblConsEstGemsFiscais("IcmsSt") + TblConsEstGemsFiscais("IpiCredito")
                VrContabil = VrContabil - PautaFiscal70
                VrIcmsBase = TblConsEstGemsFiscais("IcmsBase") - PautaFiscal70
                PautaFiscal70 = 0
                '****************************************************************************************************************
                MascTip = "#############": MascCpo = VrContabil * 100: Mascara
                Print #70, MascRet;                                                                  '056/068  VALOR TOTAL
                MascTip = "##############": MascCpo = MStr(VrIcmsBase * 100): Mascara
                Print #70, MascRet;                                                                  '069/082  BASE CALCULO
                MascTip = "##############": MascCpo = MStr(TblConsEstGemsFiscais("IcmsImposto") * 100): Mascara
                Print #70, MascRet;                                                                  '083/096  VALOR DO ICMS
                MascTip = "##############": MascCpo = MStr(TblConsEstGemsFiscais("IcmsIsento") * 100): Mascara
                Print #70, MascRet;                                                                  '097/110  ISENTO NAO TRIBUTADO
                MascTip = "##############": MascCpo = MStr(TblConsEstGemsFiscais("IcmsOutras") * 100): Mascara
                Print #70, MascRet;                                                                  '111/124  OUTRAS
                Print #70, "1";                                                                      '125/125  MODALIDADE - 1-CIF/ 2-FOB
                Print #70, "N"
                Seq70 = Seq70 + 1
                '****************************************************************************************************************
                TblConsEstGemsFiscais.MoveNext
                Set TblConsEstgems = Nothing
                Set TblConsFornecedor = Nothing
            Wend
            Set TblConsEstGemsFiscais = Nothing
        End If
    End If
    If ChkArq(75).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 75 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 75      "
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  FROM CadProduto"
        SQL = SQL + " WHERE Codigo IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro)"
        Set TblConsProdItem = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = TblConsProdItem(0)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblConsProdItem = Nothing
        '************************************************************************************************************************
        SQL = " SELECT * FROM  CadProduto"
        SQL = SQL + " WHERE Codigo IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivSintegraPro)"
        SQL = SQL + " ORDER BY Codigo "
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                Print #75, "75";                                                                     '001/002  TIPO 75
                Print #75, Format(MDataPri(TxtInicial), "YYYYMMDD");                                 '003/010  DATA INICIAL
                Print #75, Format(MDataUlt(TxtInicial), "YYYYMMDD");                                 '011/018  DATA FINAL
                Print #75, Left(MCod(TblConsProd("Codigo"), "P") + Space(14), 14);                    '019/032  CODIGO PRODUTO
                If Not (IsNull(TblConsProd("Dip"))) Then
                    Print #75, Left(TblConsProd("Dip") + Space(8), 8);                               '033/040  CODIGO MERCOSUL
                Else
                    Print #75, "00000000";                                                           '033/040  CODIGO MERCOSUL
                End If
                '****************************************************************************************************************
                Print #75, Left(TblConsProd("NomeComplementar") + Space(53), 53);                    '041/093  DESCRICAO PRODUTO
                Print #75, Left(TblConsProd("Unidade") + Space(6), 6);                               '094/099  UNIDADE
                '****************************************************************************************************************
                Print #75, PFormat(Int(TblConsProd("SintegraIpi")), "#####");                        '100/104  ALIQUOTA IPI
                Print #75, PFormat(Int(TblConsProd("SintegraIcm")) * 100, "####");                   '105/108  ALIQUOTA ICMS
                Print #75, PFormat(Int(TblConsProd("SintegraReducao")), "#####");                    '109/113  REDUCAO ICMS
                '****************************************************************************************************************
                BaseCalcSt# = 0
                MascTip = "#############": MascCpo = BaseCalcSt#: Mascara
                Print #75, MascRet                                                                   '114/126  BASE CALC ST
                '****************************************************************************************************************
                Seq75 = Seq75 + 1
                TblConsProd.MoveNext
            Wend
            '********************************************************************************************************************
            Set TblConsPro = Nothing
            '********************************************************************************************************************
        End If
        Set TblConsProdItem = Nothing
    End If
    Close
    If ChkArq(50).Value = 1 Then
        '************************************************************************************************************************
        Sort64 PastaLinner + "ARQUIVO.050", PastaLinner + "ARQUIVO.T50", "K 1,56 122,125"
        Open PastaLinner + "ARQUIVO.T50" For Input As #1
        Open PastaLinner + "ARQUIVO.050" For Output As #2
        '************************************************************************************************************************
        Seq50 = 0: WA = "": VrTotal = 0: VrBase = 0: VrIcms = 0: VrIsenta = 0: VrOutras = 0
        '************************************************************************************************************************
        Okk = False
        '************************************************************************************************************************
        VrTotal = 0
        VrBase = 0
        VrIcms = 0
        VrIsenta = 0
        VrOutras = 0
        '************************************************************************************************************************
        While Not (EOF(1))
            Line Input #1, WW
            If WA = "" Then WA = Left(WW, 56) + Mid(WW, 122, 4): Wz = WW
            If WA <> Left(WW, 56) + Mid(WW, 122, 4) Then
                Print #2, Mid(Wz, 1, 56);
                MascTip = "#############": MascCpo = VrTotal: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrBase: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrIcms: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrIsenta: Mascara: Print #2, MascRet;
                MascTip = "#############": MascCpo = VrOutras: Mascara: Print #2, MascRet;
                Print #2, Mid(Wz, 122)
                Seq50 = Seq50 + 1
                WA = Left(WW, 56) + Mid(WW, 122, 4): Wz = WW
                VrTotal = 0: VrBase = 0: VrIcms = 0: VrIsenta = 0: VrOutras = 0
                Okk = True
            End If
            VrTotal = VrTotal + Mid(WW, 57, 13)
            VrBase = VrBase + Mid(WW, 70, 13)
            VrIcms = VrIcms + Mid(WW, 83, 13)
            VrIsenta = VrIsenta + Mid(WW, 96, 13)
            VrOutras = VrOutras + Mid(WW, 109, 13)
        Wend
        If Okk = True Or VrTotal <> 0 Or VrBase <> 0 Or VrIcms <> 0 Or VrIsenta <> 0 Or VrOutras <> 0 Then
            Print #2, Mid(Wz, 1, 56);
            MascTip = "#############": MascCpo = VrTotal: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrBase: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrIcms: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrIsenta: Mascara: Print #2, MascRet;
            MascTip = "#############": MascCpo = VrOutras: Mascara: Print #2, MascRet;
            Print #2, Mid(Wz, 122)
            Seq50 = Seq50 + 1
        End If
        Close #1
        Close #2
        '************************************************************************************************************************
        Kill PastaLinner + "ARQUIVO.T50"
        '************************************************************************************************************************
    End If
    If ChkArq(54).Value = 1 Then
        '************************************************************************************************************************
        Sort64 PastaLinner + "ARQUIVO.054", PastaLinner + "ARQUIVO.T54", "K 3,16 22,27 35,37"
        Open PastaLinner + "ARQUIVO.T54" For Input As #1
        Open PastaLinner + "ARQUIVO.054" For Output As #2
        '************************************************************************************************************************
        WA = "": seqs! = 0
        '************************************************************************************************************************
        While Not (EOF(1))
            Line Input #1, WW
            If WA = "" Then WA = Left(WW, 27)
            If WA <> Left(WW, 27) Then
                WA = Left(WW, 27)
                seqs! = 0
            End If
            seqs! = seqs! + 1
            If Mid$(WW, 35, 3) <= "900" Then
                Print #2, Mid(WW, 1, 34);
                Print #2, MFormat(seqs!, "###");
                Print #2, Mid(WW, 38)
            Else
                Print #2, WW
            End If
        Wend
        Close #1
        Close #2
        '************************************************************************************************************************
        Kill PastaLinner + "ARQUIVO.T54"
        '************************************************************************************************************************
    End If
    If ChkArq(90).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** REGISTRO TIPO 90 *************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 90      "
        '************************************************************************************************************************
        Open PastaLinner + "ARQUIVO.090" For Output As #90
        Seq90 = 1
        If Seq50 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq51 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq53 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq54 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq60 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq61 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq65 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq70 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq75 > 0 Then
            Seq90 = Seq90 + 1
        End If
        If Seq50 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "50";
            Print #90, MFormat(Seq50, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq51 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "51";
            Print #90, MFormat(Seq51, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq53 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "53";
            Print #90, MFormat(Seq53, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq54 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "54";
            Print #90, MFormat(Seq54, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq60 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "60";
            Print #90, MFormat(Seq60, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq61 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "61";
            Print #90, MFormat(Seq61, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq65 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "65";
            Print #90, MFormat(Seq65, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq70 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "70";
            Print #90, MFormat(Seq70, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        If Seq75 > 0 Then
            Print #90, "90";
            MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
            Print #90, MascRet;                                                                                                            '003/016  CNPJ
            MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
            If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
            If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
            Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
            Print #90, "75";
            Print #90, MFormat(Seq75, "########");
            Print #90, Space(85);
            Print #90, MFormat(Seq90, "#")
        End If
        SeqReg! = Seq50 + Seq51 + Seq53 + Seq54 + Seq60 + Seq61 + Seq65 + Seq70 + Seq75 + Seq90 + 2
        Print #90, "90";
        MascTip = "##############": MascCpo = MStr(TblConsEmpresa("Cnpj")): Mascara
        Print #90, MascRet;                                                                                                            '003/016  CNPJ
        MascTip = "99999999999999": MascCpo = MStr(TblConsEmpresa("Ie")): Mascara
        If Left(TblConsEmpresa("Ie"), 1) = "0" And Mid(TblConsEmpresa("Ie"), 2, 1) <> "0" Then MascRet = "0" + Trim(MascRet)
        If Left(TblConsEmpresa("Ie"), 2) = "00" And Mid(TblConsEmpresa("Ie"), 3, 1) <> "0" Then MascRet = "00" + Trim(MascRet)
        If Left(TblConsEmpresa("Ie"), 3) = "000" Then MascRet = "000" + Trim(MascRet)
        Print #90, Left(Trim(MascRet) + Space(14), 14);                                                                                '017/030  IE
        Print #90, "99";
        Print #90, MFormat(SeqReg!, "########");
        Print #90, Space(85);
        Print #90, MFormat(Seq90, "#")
        Close #90
    End If
    Close
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    If Seq50 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 50"
        Sort64 PastaLinner + "ARQUIVO.050", PastaLinner + "ARQUIVO.050", "K 1,2 31,38 46,51"
    End If
    If Seq51 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 51"
        Sort64 PastaLinner + "ARQUIVO.051", PastaLinner + "ARQUIVO.051", "K 1,2 31,38"
    End If
    If Seq53 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 53"
        Sort64 PastaLinner + "ARQUIVO.053", PastaLinner + "ARQUIVO.053", "K 1,2 31,38"
    End If
    If Seq54 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 54"
        Sort64 PastaLinner + "ARQUIVO.054", PastaLinner + "ARQUIVO.054", "K 3,16 19,21 22,27 35,37"
    End If
    If Seq70 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 70"
        Sort64 PastaLinner + "ARQUIVO.070", PastaLinner + "ARQUIVO.070", "K 1,2 31,38"
    End If
    If Seq75 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 75"
        Sort64 PastaLinner + "ARQUIVO.075", PastaLinner + "ARQUIVO.075", "K 19,32"
    End If
    '****************************************************************************************************************************
    If OptEntrada.Value = True Then
        ArqSint = UCase(Replace(TxtArquivo, ".", "Ent."))
        Open ArqSint For Output As #1
    Else
        ArqSint = UCase(TxtArquivo)
        Open ArqSint For Append As #1
    End If
    '****************************************************************************************************************************
    For AA = 1 To 9
        If AA = 1 Then Arq = PastaLinner + "ARQUIVO.010"
        If AA = 2 Then Arq = PastaLinner + "ARQUIVO.011"
        If AA = 3 And Seq50 > 0 Then Arq = PastaLinner + "ARQUIVO.050"
        If AA = 4 And Seq51 > 0 Then Arq = PastaLinner + "ARQUIVO.051"
        If AA = 5 And Seq53 > 0 Then Arq = PastaLinner + "ARQUIVO.053"
        If AA = 6 And Seq54 > 0 Then Arq = PastaLinner + "ARQUIVO.054"
        If AA = 7 And Seq70 > 0 Then Arq = PastaLinner + "ARQUIVO.070"
        If AA = 8 And Seq75 > 0 Then Arq = PastaLinner + "ARQUIVO.075"
        If AA = 9 Then Arq = PastaLinner + "ARQUIVO.090"
        If ArquivExiste(Arq) Then
            Close #99
            '********************************************************************************************************************
            Me.Caption = "Processando : GRAVANDO " + Arq
            '********************************************************************************************************************
            Open Arq For Input As #99
            While Not EOF(99)
                Line Input #99, Dados
                If Val(Left(Dados, 2)) > 0 Then
                    Print #1, Dados
                End If
            Wend
            Close #99
            Kill Arq
        End If
    Next AA
    Close
    Screen.MousePointer = 0
    Me.Caption = Titulo
    RetVal = Shell("NOTEPAD.EXE " + ArqSint, vbMaximizedFocus)
End Sub
Private Sub CmdAgrupar_Click()
    ArqEntrada = UCase(Replace(TxtArquivo, ".", "Ent."))
    ArqSaida = UCase(Replace(TxtArquivo, ".", "Sai."))
    If ArquivExiste(ArqEntrada) = False Then
        MsgBox "Não existe o Arquivo : " + ArqEntrada + "...", vbCritical, "Atenção !!!"
        Exit Sub
    End If
    If ArquivExiste(ArqSaida) = False Then
        MsgBox "Não existe o Arquivo : " + ArqSaida + "...", vbCritical, "Atenção !!!"
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    CmdAgrupar.Enabled = False
    '****************************************************************************************************************************
    Open PastaLinner + "ARQUIVO.010" For Output As #10: Seq10! = 0
    Open PastaLinner + "ARQUIVO.011" For Output As #11: Seq11! = 0
    Open PastaLinner + "ARQUIVO.050" For Output As #50: Seq50 = 0
    Open PastaLinner + "ARQUIVO.051" For Output As #51: Seq51 = 0
    Open PastaLinner + "ARQUIVO.053" For Output As #53: Seq53 = 0
    Open PastaLinner + "ARQUIVO.054" For Output As #54: Seq54 = 0
    Open PastaLinner + "ARQUIVO.060" For Output As #60: Seq60 = 0
    Open PastaLinner + "ARQUIVO.061" For Output As #61: Seq61 = 0
    Open PastaLinner + "ARQUIVO.065" For Output As #65: Seq65 = 0
    Open PastaLinner + "ARQUIVO.070" For Output As #70: Seq70 = 0
    Open PastaLinner + "ARQUIVO.074" For Output As #74: Seq74 = 0
    Open PastaLinner + "ARQUIVO.075" For Output As #75: Seq75 = 0
    Open PastaLinner + "ARQUIVO.085" For Output As #85: Seq85 = 0
    Open PastaLinner + "ARQUIVO.086" For Output As #86: Seq86 = 0
    Open PastaLinner + "ARQUIVO.090" For Output As #90: Seq90 = 0
    '****************************************************************************************************************************
    Open ArqEntrada For Input As #1
    Open ArqSaida For Input As #2
    '****************************************************************************************************************************
    Sequencial! = 0
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(ArqEntrada)
    
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = "Analisando Entradas ..."
    '****************************************************************************************************************************
    While Not (EOF(1))
        Line Input #1, WW
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + Len(WW):
        '************************************************************************************************************************
        If Left(WW, 2) = "10" Then Print #10, WW: Seq10! = Seq10! + 1
        If Left(WW, 2) = "11" Then Print #11, WW: Seq11! = Seq11! + 1
        If Left(WW, 2) = "50" Then Print #50, WW: Seq50 = Seq50 + 1
        If Left(WW, 2) = "51" Then Print #51, WW: Seq51 = Seq51 + 1
        If Left(WW, 2) = "53" Then Print #53, WW: Seq53 = Seq53 + 1
        If Left(WW, 2) = "54" Then Print #54, WW: Seq54 = Seq54 + 1
        If Left(WW, 2) = "60" Then Print #60, WW: Seq60 = Seq60 + 1
        If Left(WW, 2) = "61" Then Print #61, WW: Seq61 = Seq61 + 1
        If Left(WW, 2) = "65" Then Print #65, WW: Seq65 = Seq65 + 1
        If Left(WW, 2) = "70" Then Print #70, WW: Seq70 = Seq70 + 1
        If Left(WW, 2) = "74" Then Print #74, WW: Seq74 = Seq74 + 1
        If Left(WW, 2) = "75" Then Print #75, WW: Seq75 = Seq75 + 1
        If Left(WW, 2) = "85" Then Print #85, WW: Seq85 = Seq85 + 1
        If Left(WW, 2) = "86" Then Print #86, WW: Seq86 = Seq86 + 1
        If Left(WW, 2) = "90" Then Print #90, WW
    Wend
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(ArqSaida)
    
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = "Analisando Saídas ..."
    '****************************************************************************************************************************
    While Not (EOF(2))
        Line Input #2, WW
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + Len(WW):
        '************************************************************************************************************************
        If Not (Left(WW, 2) = "10" Or Left(WW, 2) = "11") Then
            If Left(WW, 2) = "50" Then Print #50, WW: Seq50 = Seq50 + 1
            If Left(WW, 2) = "51" Then Print #51, WW: Seq51 = Seq51 + 1
            If Left(WW, 2) = "53" Then Print #53, WW: Seq53 = Seq53 + 1
            If Left(WW, 2) = "54" Then Print #54, WW: Seq54 = Seq54 + 1
            If Left(WW, 2) = "60" Then Print #60, WW: Seq60 = Seq60 + 1
            If Left(WW, 2) = "61" Then Print #61, WW: Seq61 = Seq61 + 1
            If Left(WW, 2) = "65" Then Print #65, WW: Seq65 = Seq65 + 1
            If Left(WW, 2) = "70" Then Print #70, WW: Seq70 = Seq70 + 1
            If Left(WW, 2) = "74" Then Print #74, WW: Seq74 = Seq74 + 1
            If Left(WW, 2) = "75" Then Print #75, WW: Seq75 = Seq75 + 1
            If Left(WW, 2) = "85" Then Print #85, WW: Seq85 = Seq85 + 1
            If Left(WW, 2) = "86" Then Print #86, WW: Seq86 = Seq86 + 1
           'If Left(WW, 2) = "90" Then Print #90, WW
        End If
    Wend
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    If Seq50 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 50": DoEvents
        Sort64 PastaLinner + "ARQUIVO.050", PastaLinner + "ARQUIVO.050", "K 31,38 43,53"
    End If
    If Seq51 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 51": DoEvents
        Sort64 PastaLinner + "ARQUIVO.051", PastaLinner + "ARQUIVO.051", "K 31,38 43,53"
    End If
    If Seq53 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 53": DoEvents
        Sort64 PastaLinner + "ARQUIVO.053", PastaLinner + "ARQUIVO.053", "K 31,38 43,53"
    End If
    If Seq54 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 54": DoEvents
        Sort64 PastaLinner + "ARQUIVO.054", PastaLinner + "ARQUIVO.054", "K 3,16 19,21 22,27 35,37"
    End If
    If Seq61 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 61": DoEvents
        Sort64 PastaLinner + "ARQUIVO.061", PastaLinner + "ARQUIVO.061", "K 19,32"
    End If
    If Seq65 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 65": DoEvents
        Sort64 PastaLinner + "ARQUIVO.065", PastaLinner + "ARQUIVO.065", "K 19,32"
    End If
    If Seq70 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 70": DoEvents
        Sort64 PastaLinner + "ARQUIVO.070", PastaLinner + "ARQUIVO.070", "K 31,38 43,53"
    End If
    If Seq74 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 74": DoEvents
        Sort64 PastaLinner + "ARQUIVO.074", PastaLinner + "ARQUIVO.074", "K 19,32"
    End If
    If Seq75 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 75": DoEvents
        Sort64 PastaLinner + "ARQUIVO.075", PastaLinner + "ARQUIVO.075", "K 19,32"
    End If
    If Seq85 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 85": DoEvents
        Sort64 PastaLinner + "ARQUIVO.085", PastaLinner + "ARQUIVO.085", "K 19,32"
    End If
    If Seq86 > 0 Then
        Me.Caption = "Processando : CLASSIFICANDO REGISTRO 86": DoEvents
        Sort64 PastaLinner + "ARQUIVO.086", PastaLinner + "ARQUIVO.086", "K 19,32"
    End If
    '****************************************************************************************************************************
    Me.Caption = "Processando : CLASSIFICANDO REGISTRO 90": DoEvents
    Sort64 PastaLinner + "ARQUIVO.090", PastaLinner + "ARQUIVO.090", "K 31,32"
    '****************************************************************************************************************************
    Open TxtArquivo For Output As #1
    '****************************************************************************************************************************
    Dim OK90(99) As Boolean
    '****************************************************************************************************************************
    Seq90 = 1
    If Seq50 > 0 Then Seq90 = Seq90 + 1
    If Seq51 > 0 Then Seq90 = Seq90 + 1
    If Seq53 > 0 Then Seq90 = Seq90 + 1
    If Seq54 > 0 Then Seq90 = Seq90 + 1
    If Seq60 > 0 Then Seq90 = Seq90 + 1
    If Seq61 > 0 Then Seq90 = Seq90 + 1
    If Seq65 > 0 Then Seq90 = Seq90 + 1
    If Seq70 > 0 Then Seq90 = Seq90 + 1
    If Seq74 > 0 Then Seq90 = Seq90 + 1
    If Seq75 > 0 Then Seq90 = Seq90 + 1
    If Seq85 > 0 Then Seq90 = Seq90 + 1
    If Seq86 > 0 Then Seq90 = Seq90 + 1
    '****************************************************************************************************************************
    For AA = 1 To 15
        If AA = 1 Then Arq = PastaLinner + "ARQUIVO.010"
        If AA = 2 Then Arq = PastaLinner + "ARQUIVO.011"
        If AA = 3 And Seq50 > 0 Then Arq = PastaLinner + "ARQUIVO.050"
        If AA = 4 And Seq51 > 0 Then Arq = PastaLinner + "ARQUIVO.051"
        If AA = 5 And Seq53 > 0 Then Arq = PastaLinner + "ARQUIVO.053"
        If AA = 6 And Seq54 > 0 Then Arq = PastaLinner + "ARQUIVO.054"
        If AA = 7 And Seq60 > 0 Then Arq = PastaLinner + "ARQUIVO.060"
        If AA = 8 And Seq61 > 0 Then Arq = PastaLinner + "ARQUIVO.061"
        If AA = 9 And Seq65 > 0 Then Arq = PastaLinner + "ARQUIVO.065"
        If AA = 10 And Seq70 > 0 Then Arq = PastaLinner + "ARQUIVO.070"
        If AA = 11 And Seq74 > 0 Then Arq = PastaLinner + "ARQUIVO.074"
        If AA = 12 And Seq75 > 0 Then Arq = PastaLinner + "ARQUIVO.075"
        If AA = 13 And Seq85 > 0 Then Arq = PastaLinner + "ARQUIVO.085"
        If AA = 14 And Seq86 > 0 Then Arq = PastaLinner + "ARQUIVO.086"
        If AA = 15 Then
           Arq = PastaLinner + "ARQUIVO.090"
           'Open PastaLinner + "ARQUIVO.090" For Output As #90
        End If
        If ArquivExiste(Arq) Then
            Close #99
            '********************************************************************************************************************
            Me.Caption = "Processando : GRAVANDO " + Arq: DoEvents
            '********************************************************************************************************************
            If AA = 12 Then AcPro$ = "": Seq75 = 0
            '********************************************************************************************************************
            Seq99! = 0
            Open Arq For Input As #99
            While Not EOF(99)
                Line Input #99, Dados
                If Val(Left(Dados, 2)) > 0 Then
                    If AA <> 13 Then
                        If AA <> 12 Then
                            If Len(Trim(Dados)) > 0 Then Print #1, Dados
                        Else
                            If Len(Trim(Dados)) > 0 Then
                                If AcPro$ <> Mid(Dados, 19, 14) Then
                                    Print #1, Dados
                                    Seq75 = Seq75 + 1
                                    AcPro$ = Mid(Dados, 19, 14)
                                End If
                            End If
                        End If
                    Else
                        Seq99! = Seq50! + Seq51! + Seq53! + Seq54! + Seq60! + Seq61! + Seq65! + Seq70! + Seq74! + Seq75! + Seq85! + Seq86! + Seq90!
                        If OK90(50) = False And Mid(Dados, 31, 2) = "50" Then Print #1, Left(Dados, 32); MFormat(Seq50!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(50) = True
                        If OK90(51) = False And Mid(Dados, 31, 2) = "51" Then Print #1, Left(Dados, 32); MFormat(Seq51!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(51) = True
                        If OK90(53) = False And Mid(Dados, 31, 2) = "53" Then Print #1, Left(Dados, 32); MFormat(Seq53!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(53) = True
                        If OK90(54) = False And Mid(Dados, 31, 2) = "54" Then Print #1, Left(Dados, 32); MFormat(Seq54!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(54) = True
                        If OK90(60) = False And Mid(Dados, 31, 2) = "60" Then Print #1, Left(Dados, 32); MFormat(Seq60!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(60) = True
                        If OK90(61) = False And Mid(Dados, 31, 2) = "61" Then Print #1, Left(Dados, 32); MFormat(Seq61!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(61) = True
                        If OK90(65) = False And Mid(Dados, 31, 2) = "65" Then Print #1, Left(Dados, 32); MFormat(Seq65!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(65) = True
                        If OK90(70) = False And Mid(Dados, 31, 2) = "70" Then Print #1, Left(Dados, 32); MFormat(Seq70!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(70) = True
                        If OK90(74) = False And Mid(Dados, 31, 2) = "74" Then Print #1, Left(Dados, 32); MFormat(Seq74!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(74) = True
                        If OK90(75) = False And Mid(Dados, 31, 2) = "75" Then Print #1, Left(Dados, 32); MFormat(Seq75!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(75) = True
                        If OK90(85) = False And Mid(Dados, 31, 2) = "85" Then Print #1, Left(Dados, 32); MFormat(Seq85!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(85) = True
                        If OK90(86) = False And Mid(Dados, 31, 2) = "86" Then Print #1, Left(Dados, 32); MFormat(Seq86!, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(86) = True
                        If OK90(99) = False And Mid(Dados, 31, 2) = "99" Then Print #1, Left(Dados, 32); MFormat(Seq99! + 2, "########") + Space(85) + MFormat(Seq90!, "#"): OK90(99) = True
                    End If
                End If
            Wend
            Close #99
            Kill Arq
        End If
    Next AA
    Close
    CmdImpOk.Enabled = True
    CmdAgrupar.Enabled = True
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtArquivo
    FrmCaminho.Show
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


