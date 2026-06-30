VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivSpedPisCofins 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerador do Sped Pis Cofins"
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
   Icon            =   "FrmLivSpedPisCofins.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   60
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
      Begin VB.Frame FraSqlldr 
         Height          =   500
         Left            =   5340
         TabIndex        =   78
         Top             =   6060
         Visible         =   0   'False
         Width           =   5205
         Begin VB.Label LblSqlLdrReg 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Registro Apuração : 000000000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   240
            Left            =   1155
            TabIndex        =   79
            Top             =   180
            Width           =   2865
         End
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8880
         TabIndex        =   70
         Top             =   5900
         Width           =   385
      End
      Begin Threed.SSCommand CmdTeste 
         Height          =   875
         Left            =   3240
         TabIndex        =   69
         ToolTipText     =   "Verificar Inconsistência nas Movimentações"
         Top             =   5400
         Width           =   795
         _Version        =   65536
         _ExtentX        =   1402
         _ExtentY        =   1543
         _StockProps     =   78
         Caption         =   "&Auditor"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":08CA
      End
      Begin VB.CheckBox Chktodas 
         Caption         =   "Check1"
         Height          =   210
         Left            =   4150
         TabIndex        =   59
         ToolTipText     =   "Marcar Todas"
         Top             =   240
         Width           =   195
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   285
         Left            =   4250
         TabIndex        =   52
         Top             =   5900
         Width           =   4530
      End
      Begin VB.Frame Frame1 
         Caption         =   "DADOS DO CONTABILISTA"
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
         Height          =   3700
         Left            =   4080
         TabIndex        =   12
         Top             =   1680
         Width           =   7335
         Begin VB.TextBox TxtEmail 
            Height          =   285
            Left            =   1350
            MaxLength       =   60
            TabIndex        =   36
            Top             =   2425
            Width           =   5885
         End
         Begin VB.TextBox TxtFax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5880
            MaxLength       =   12
            TabIndex        =   24
            Top             =   875
            Width           =   1350
         End
         Begin VB.TextBox TxtFone 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3660
            MaxLength       =   12
            TabIndex        =   22
            Top             =   875
            Width           =   1450
         End
         Begin VB.TextBox TxtBairro 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   32
            Top             =   1805
            Width           =   5900
         End
         Begin VB.TextBox TxtComplemento 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   34
            Top             =   2115
            Width           =   5900
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   6420
            MaxLength       =   5
            TabIndex        =   30
            Top             =   1495
            Width           =   780
         End
         Begin VB.TextBox TxtEndereco 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   29
            Top             =   1495
            Width           =   5070
         End
         Begin VB.TextBox TxtCep 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1350
            MaxLength       =   8
            TabIndex        =   26
            Top             =   1185
            Width           =   960
         End
         Begin VB.TextBox TxtCrc 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   20
            Top             =   875
            Width           =   1450
         End
         Begin VB.TextBox TxtIeRg 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   6000
            MaxLength       =   11
            TabIndex        =   18
            Top             =   565
            Width           =   1230
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   16
            Top             =   565
            Width           =   1680
         End
         Begin VB.TextBox TxtContabilista 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   14
            Top             =   255
            Width           =   5870
         End
         Begin VB.TextBox TxtCpfDiretor 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5670
            MaxLength       =   11
            TabIndex        =   40
            Top             =   2735
            Width           =   1580
         End
         Begin VB.TextBox TxtNomeDiretor 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   38
            Top             =   2735
            Width           =   3780
         End
         Begin VB.TextBox TxtQualificacaoDiretor 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   42
            Top             =   3045
            Width           =   3150
         End
         Begin VB.TextBox TxtQualificacaoCodDiretor 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   6480
            MaxLength       =   3
            TabIndex        =   44
            Top             =   3050
            Width           =   780
         End
         Begin VB.TextBox TxtQualificacaoCod 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   6480
            MaxLength       =   3
            TabIndex        =   48
            Top             =   3355
            Width           =   780
         End
         Begin VB.TextBox TxtQualificacao 
            Height          =   285
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   46
            Top             =   3355
            Width           =   3150
         End
         Begin VB.Label LblEmail 
            AutoSize        =   -1  'True
            Caption         =   "&Email :"
            Height          =   210
            Left            =   150
            TabIndex        =   35
            Top             =   2425
            Width           =   450
         End
         Begin VB.Label LblFax 
            AutoSize        =   -1  'True
            Caption         =   "&Fax :"
            Height          =   210
            Left            =   5220
            TabIndex        =   23
            Top             =   875
            Width           =   360
         End
         Begin VB.Label LblFone 
            AutoSize        =   -1  'True
            Caption         =   "&Fone :"
            Height          =   210
            Left            =   3090
            TabIndex        =   21
            Top             =   875
            Width           =   450
         End
         Begin VB.Label LblBairro 
            AutoSize        =   -1  'True
            Caption         =   "&Bairro :"
            Height          =   210
            Left            =   150
            TabIndex        =   31
            Top             =   1805
            Width           =   525
         End
         Begin VB.Label LblComplemento 
            AutoSize        =   -1  'True
            Caption         =   "&Complemento :"
            Height          =   210
            Left            =   150
            TabIndex        =   33
            Top             =   2115
            Width           =   1050
         End
         Begin VB.Label LblEndereco 
            AutoSize        =   -1  'True
            Caption         =   "&Endereço :"
            Height          =   210
            Left            =   150
            TabIndex        =   28
            Top             =   1495
            Width           =   780
         End
         Begin VB.Label LblCepDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   2355
            TabIndex        =   27
            Top             =   1185
            Width           =   4865
         End
         Begin VB.Label LblCep 
            AutoSize        =   -1  'True
            Caption         =   "&Cep :"
            Height          =   210
            Left            =   150
            TabIndex        =   25
            Top             =   1185
            Width           =   375
         End
         Begin VB.Label LblCrc 
            AutoSize        =   -1  'True
            Caption         =   "&Crc :"
            Height          =   210
            Left            =   150
            TabIndex        =   19
            Top             =   875
            Width           =   345
         End
         Begin VB.Label LblIeRg 
            AutoSize        =   -1  'True
            Caption         =   "&Inscr.Est./Rg :"
            Height          =   210
            Left            =   4905
            TabIndex        =   17
            Top             =   565
            Width           =   1005
         End
         Begin VB.Label LblCnpjCpf 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   150
            TabIndex        =   15
            Top             =   565
            Width           =   345
         End
         Begin VB.Label LblContabilista 
            AutoSize        =   -1  'True
            Caption         =   "&Contabilista :"
            Height          =   210
            Left            =   150
            TabIndex        =   13
            Top             =   255
            Width           =   915
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   330
            Left            =   5250
            TabIndex        =   39
            Top             =   2780
            Width           =   345
         End
         Begin VB.Label LblDiretor 
            AutoSize        =   -1  'True
            Caption         =   "&Diretor :"
            Height          =   210
            Left            =   150
            TabIndex        =   37
            Top             =   2735
            Width           =   570
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "&Qualif.Diretor :"
            Height          =   210
            Left            =   150
            TabIndex        =   41
            Top             =   3045
            Width           =   1035
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qualificação :"
            Height          =   210
            Left            =   4905
            TabIndex        =   43
            Top             =   3080
            Width           =   1320
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Cod.Qualificação :"
            Height          =   210
            Left            =   4905
            TabIndex        =   47
            Top             =   3360
            Width           =   1320
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Qualif.Contador:"
            Height          =   210
            Left            =   150
            TabIndex        =   45
            Top             =   3360
            Width           =   1170
         End
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H00FFFFEC&
         Height          =   1260
         Left            =   4110
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   420
         Width           =   3345
      End
      Begin VB.Frame Frame2 
         Height          =   4500
         Left            =   60
         TabIndex        =   1
         Top             =   0
         Width           =   3975
         Begin VB.CheckBox ChkCancDesc 
            Caption         =   "Canc. e Inutilizável"
            CausesValidation=   0   'False
            ForeColor       =   &H00800080&
            Height          =   255
            Left            =   1920
            TabIndex        =   74
            Top             =   3240
            Width           =   1965
         End
         Begin Threed.SSCheck ChkTrib 
            Height          =   255
            Left            =   1920
            TabIndex        =   73
            Top             =   2940
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "Mandar apenas Tributados"
            ForeColor       =   255
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Frame Frame3 
            Caption         =   "Finalidade do Arquivo:"
            Height          =   855
            Left            =   0
            TabIndex        =   66
            Top             =   1260
            Width           =   3975
            Begin VB.TextBox TxtRecibo 
               Height          =   285
               Left            =   150
               MaxLength       =   41
               TabIndex        =   71
               ToolTipText     =   "Tempo em minutos"
               Top             =   450
               Visible         =   0   'False
               Width           =   3810
            End
            Begin VB.OptionButton OptFinalidade 
               Caption         =   "Retificação"
               Height          =   210
               Index           =   1
               Left            =   2730
               TabIndex        =   68
               Top             =   210
               Width           =   1155
            End
            Begin VB.OptionButton OptFinalidade 
               Caption         =   "Original"
               Height          =   210
               Index           =   0
               Left            =   1860
               TabIndex        =   67
               Top             =   180
               Value           =   -1  'True
               Width           =   855
            End
            Begin VB.Label LblRecibo 
               AutoSize        =   -1  'True
               Caption         =   "&Recibo :"
               Height          =   210
               Left            =   120
               TabIndex        =   72
               Top             =   270
               Visible         =   0   'False
               Width           =   585
            End
         End
         Begin VB.TextBox TxtCommit 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2850
            MaxLength       =   10
            TabIndex        =   64
            ToolTipText     =   "Tempo em minutos"
            Top             =   3690
            Width           =   870
         End
         Begin VB.CheckBox ChkSqldr 
            Caption         =   "Usar SqlLdr"
            Height          =   255
            Left            =   570
            TabIndex        =   63
            Top             =   3705
            Width           =   1455
         End
         Begin VB.CheckBox ChkGera 
            Caption         =   "Saídas (Ecfs)"
            Height          =   255
            Index           =   2
            Left            =   90
            TabIndex        =   62
            Top             =   3360
            Width           =   1600
         End
         Begin VB.CheckBox ChkGera 
            Caption         =   "Saídas (Pedidos)"
            Height          =   255
            Index           =   1
            Left            =   90
            TabIndex        =   61
            Top             =   3120
            Width           =   1600
         End
         Begin VB.CheckBox ChkGera 
            Caption         =   "Entradas (Gems)"
            Height          =   255
            Index           =   0
            Left            =   90
            TabIndex        =   60
            Top             =   2880
            Width           =   1600
         End
         Begin VB.CheckBox ChkMesTodo 
            Caption         =   "Simular Período Completo"
            Height          =   285
            Left            =   1080
            TabIndex        =   10
            Top             =   2520
            Width           =   2115
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2445
            MaxLength       =   10
            TabIndex        =   5
            Top             =   2190
            Width           =   1200
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   885
            MaxLength       =   10
            TabIndex        =   3
            Top             =   2190
            Width           =   1200
         End
         Begin VB.Label LblCancelados 
            AutoSize        =   -1  'True
            Caption         =   "Enviará Cancelados  e Inutilizável"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   360
            TabIndex        =   77
            Top             =   900
            Width           =   3255
         End
         Begin VB.Line Line4 
            X1              =   1830
            X2              =   1830
            Y1              =   2835
            Y2              =   3645
         End
         Begin VB.Line Line3 
            X1              =   30
            X2              =   3990
            Y1              =   3630
            Y2              =   3630
         End
         Begin VB.Line Line1 
            X1              =   30
            X2              =   3990
            Y1              =   2820
            Y2              =   2820
         End
         Begin VB.Label LblCommit 
            AutoSize        =   -1  'True
            Caption         =   "&Commit :"
            Height          =   210
            Left            =   2130
            TabIndex        =   65
            Top             =   3705
            Width           =   600
         End
         Begin VB.Image Image2 
            BorderStyle     =   1  'Fixed Single
            Height          =   555
            Left            =   120
            Picture         =   "FrmLivSpedPisCofins.frx":11A4
            Stretch         =   -1  'True
            Top             =   180
            Width           =   1365
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   0
            TabIndex        =   9
            Top             =   4080
            Width           =   3975
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2205
            TabIndex        =   4
            Top             =   2190
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo :"
            Height          =   210
            Left            =   120
            TabIndex        =   2
            Top             =   2190
            Width           =   630
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   5840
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
         Height          =   285
         Left            =   4250
         Top             =   5415
         Visible         =   0   'False
         Width           =   3465
         _ExtentX        =   6112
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
         Picture         =   "FrmLivSpedPisCofins.frx":CAAE
         FillStyle       =   1
         Value           =   50
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   855
         Left            =   9420
         TabIndex        =   53
         ToolTipText     =   "Sair"
         Top             =   5415
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1499
         _StockProps     =   78
         Caption         =   "&Sair"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":CACA
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   870
         Index           =   0
         Left            =   60
         TabIndex        =   54
         ToolTipText     =   "Gerar Tabela Auxiliar da Apuração"
         Top             =   5400
         Width           =   795
         _Version        =   65536
         _ExtentX        =   1402
         _ExtentY        =   1543
         _StockProps     =   78
         Caption         =   "&Apuração"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":CDE4
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   875
         Index           =   1
         Left            =   1630
         TabIndex        =   55
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5400
         Width           =   795
         _Version        =   65536
         _ExtentX        =   1402
         _ExtentY        =   1543
         _StockProps     =   78
         Caption         =   "&Gerar Txt"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":D0FE
      End
      Begin Threed.SSCommand CmdCalcular 
         Height          =   870
         Left            =   840
         TabIndex        =   56
         ToolTipText     =   "Calcular Registros M sem Gerar Movimentação"
         Top             =   5400
         Width           =   795
         _Version        =   65536
         _ExtentX        =   1402
         _ExtentY        =   1543
         _StockProps     =   78
         Caption         =   "&Calcular"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":D418
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   870
         Index           =   2
         Left            =   2430
         TabIndex        =   57
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5400
         Width           =   795
         _Version        =   65536
         _ExtentX        =   1402
         _ExtentY        =   1543
         _StockProps     =   78
         Caption         =   "&Relatório"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofins.frx":D732
      End
      Begin Threed.SSCommand CmdEstorno 
         Height          =   825
         Left            =   60
         TabIndex        =   75
         Top             =   4500
         Width           =   3975
         _Version        =   65536
         _ExtentX        =   7011
         _ExtentY        =   1455
         _StockProps     =   78
         Caption         =   "Lançamentos de Estorno de Débito e Crédito"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Picture         =   "FrmLivSpedPisCofins.frx":DA4C
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   4110
         TabIndex        =   58
         Top             =   210
         Width           =   3330
      End
      Begin VB.Label LblCaminho 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4250
         TabIndex        =   51
         Top             =   5700
         Width           =   1545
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
         Left            =   8250
         TabIndex        =   50
         Top             =   5415
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.Label LblEmp 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFEC&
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
         Left            =   7725
         TabIndex        =   49
         Top             =   5415
         Visible         =   0   'False
         Width           =   525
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
         TabIndex        =   7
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
         Height          =   795
         Left            =   7440
         TabIndex        =   6
         Top             =   210
         Width           =   3900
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
         TabIndex        =   8
         Top             =   1290
         Width           =   3900
      End
   End
   Begin VB.Label LblAguarde 
      Alignment       =   2  'Center
      BackColor       =   &H000000FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AGUARDE !!!   ANALISANDO DADOS INCONSISTÊNTES"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   2055
      Left            =   2000
      TabIndex        =   76
      Top             =   2000
      Width           =   7605
   End
End
Attribute VB_Name = "FrmLivSpedPisCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************************************
Dim A As Integer
'****************************************************************************************************************************
Dim Sempre As Boolean
'****************************************************************************************************************************
Dim Apuracao  As Boolean
Dim EmpresaBase As String
Dim Linha
Dim LinhaAnalise
Dim LinhaApu As Double
Dim Linha_Timer As Double
Dim ServicoGems As Integer
Dim ServicoPedido As Integer
Dim SqlLdrTxt As String
'****************************************************************************************************************************
Dim EmpConsolidado   As String
Dim EmpConsolidadoIn As String
'****************************************************************************************************************************
Dim CancDesc As Boolean
'****************************************************************************************************************************
Dim ChkTributadoC111 As Boolean
'****************************************************************************************************************************
Dim R0 As Double
Dim R0000 As Double
Dim R0001 As Double
Dim R0100 As Double
Dim R0110 As Double
Dim R0111 As Double
Dim R0120 As Double
Dim R0140 As Double
Dim R0150 As Double
Dim R0190 As Double
Dim R0200 As Double
Dim R0205 As Double
Dim R0400 As Double
Dim R0450 As Double
Dim R0500 As Double
Dim R0600 As Double
Dim R0990 As Double
'****************************************************************************************************************************
Dim RA As Double
Dim RA001 As Double
Dim RA010 As Double
Dim RA100 As Double
Dim RA110 As Double
Dim RA170 As Double
Dim RA990 As Double
'****************************************************************************************************************************
Dim RC As Double
Dim RC001 As Double
Dim RC010 As Double
Dim RC100 As Double
Dim RC110 As Double
Dim RC111 As Double
Dim RC120 As Double
Dim RC170 As Double
Dim RC175 As Double
Dim RC180 As Double
Dim RC181 As Double
Dim RC185 As Double
Dim RC190 As Double
Dim RC191 As Double
Dim RC195 As Double
Dim RC400 As Double
Dim RC405 As Double
Dim RC481 As Double
Dim RC485 As Double
Dim RC489 As Double
Dim RC490 As Double
Dim RC491 As Double
Dim RC495 As Double
Dim RC500 As Double
Dim RC501 As Double
Dim RC505 As Double
Dim RC860 As Double
Dim RC870 As Double
Dim RC890 As Double
Dim RC990 As Double
'****************************************************************************************************************************
Dim RD As Double
Dim RD001 As Double
Dim RD010 As Double
Dim RD100 As Double
Dim RD101 As Double
Dim RD105 As Double
Dim RD200 As Double
Dim RD201 As Double
Dim RD205 As Double
Dim RD500 As Double
Dim RD501 As Double
Dim RD505 As Double
Dim RD990 As Double
'****************************************************************************************************************************
Dim RF As Double
Dim RF001 As Double
Dim RF010 As Double
Dim RF100 As Double
Dim RF120 As Double
Dim RF130 As Double
Dim RF150 As Double
Dim RF550 As Double
Dim RF600 As Double
Dim RF700 As Double
Dim RF800 As Double
Dim RF990 As Double
'****************************************************************************************************************************
Dim RM As Double
Dim RM001 As Double
Dim RM100 As Double
Dim RM105 As Double
Dim RM110 As Double
Dim RM115 As Double
Dim RM200 As Double
Dim RM205 As Double
Dim RM210 As Double
Dim RM215 As Double
Dim RM220 As Double
Dim RM225 As Double
Dim RM400 As Double
Dim RM410 As Double
Dim RM500 As Double
Dim RM505 As Double
Dim RM510 As Double
Dim RM515 As Double
Dim RM600 As Double
Dim RM605 As Double
Dim RM610 As Double
Dim RM615 As Double
Dim RM620 As Double
Dim RM625 As Double
Dim RM800 As Double
Dim RM810 As Double
Dim RM990 As Double
'********************************************************************************************************************************
Dim R1001 As Double
Dim R1010 As Double
Dim R1050 As Double
Dim R1100 As Double
Dim R1500 As Double
Dim R1900 As Double
Dim R1990 As Double
Dim R9001 As Double
Dim R9900 As Double
Dim R9990 As Double
Dim R9999 As Double
'********************************************************************************************************************************
Dim R1 As Double
Dim R9 As Double
'********************************************************************************************************************************
Dim Numerico As Double
'********************************************************************************************************************************
'********************************************************************************************************************************
Dim WithEvents TblConsEmpresa As Recordset
Attribute TblConsEmpresa.VB_VarHelpID = -1
Dim WithEvents TblConsEmpresaCep As Recordset
Attribute TblConsEmpresaCep.VB_VarHelpID = -1
Dim WithEvents TblConsLivEmpresa As Recordset
Attribute TblConsLivEmpresa.VB_VarHelpID = -1
'********************************************************************************************************************************
Dim CodigoMunicipio As String
Dim CodigoMunicipioContador As String
'********************************************************************************************************************************
Dim LayOutPresumido As Boolean
Dim Cfop556 As Boolean
'********************************************************************************************************************************
Dim TempoCommit As Double
'********************************************************************************************************************************
Dim RegApur As Double
'********************************************************************************************************************************
Dim Cst50 As Boolean
Dim Cst53 As Boolean
'********************************************************************************************************************************
Dim ReduzIcmsM210 As Integer
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    FraSqlldr.Visible = False
    FraSqlldr.Left = 4230
    FraSqlldr.Top = 5750
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Sped")) Then
        MkDir "F:\Sped"
    End If
    TxtArquivo = UCase("F:\SPED\SPEDPISCOFINS" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("SPEDPISCOFINS" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
       ChkSqldr.Value = 0
       ChkSqldr.Visible = False
    End If
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    SQL = " UPDATE LivCadEmpresa SET" + Chr(13)
    SQL = SQL + " ReduzIcmsM210 = '0' " + Chr(13)
    SQL = SQL + " WHERE ReduzIcmsM210 NOT IN ('0','1')" + Chr(13)
    SQL = SQL + " OR    ReduzIcmsM210 IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivCadEmpresa SET" + Chr(13)
    SQL = SQL + " Cfop556 = '0' " + Chr(13)
    SQL = SQL + " WHERE Cfop556 NOT IN ('0','1')" + Chr(13)
    SQL = SQL + " OR    Cfop556 IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    LblEmpresa = TblWorkEmp("Empresa") + "-" + TblConsEmpresa("Nome") + vbCrLf + "CNPJ:" + TblConsEmpresa("Cnpj")
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT ReduzIcmsM210,Cfop556 FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    ReduzIcmsM210 = MVal(TblConsEmpresa("ReduzIcmsM210"))
    Cfop556 = MVal(TblConsEmpresa("Cfop556"))
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    DatMin = MDataPri(TblWorkEmp("Data"))
    DatMax = MDataUlt(TblWorkEmp("Data"))
    TxtDataInicio = DatMin
    TxtDataTermino = DatMax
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
    End If
    DescricaoCep
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    CarregaEmpresa
    ChkGera(0).Value = Checked
    ChkGera(1).Value = Checked
    ChkGera(2).Value = Checked
    '************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        ChkSqldr.Value = Checked
        TxtCommit = "10"
    End If
    '************************************************************************************************************************
    LblCommit.Visible = False
    TxtCommit.Visible = False
    '************************************************************************************************************************
    AnalisaLivSpedPisCofinsApur
    '************************************************************************************************************************
    SQL = "SELECT ApenasTributado,TributadoC111,NVL(RegApur,'N') AS RegApur,Cancelados FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If MVal(TblConsLivEmpresa("ApenasTributado")) = 0 Then
       ChkTrib.Value = False
    Else
       ChkTrib.Value = True
    End If
    If MVal(TblConsLivEmpresa("TributadoC111")) = 0 Then
       ChkTributadoC111 = False
    Else
       ChkTributadoC111 = True
    End If
    If TblConsLivEmpresa("RegApur") = "N" Then
        Me.Hide
        MsgBox "Favor informar o Regime de Apuração para esta Empresa", vbExclamation, "Atenção !!!"
        Set TblConsLivEmpresa = Nothing
        FrmLivCadEmpresa.Show
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    ChkCancDesc.Visible = False: If Not (IsNull(TblConsLivEmpresa("Cancelados"))) Then ChkCancDesc.Value = 1: LblCancelados.Visible = True Else ChkCancDesc.Value = 0: LblCancelados.Visible = False
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Cnpj,1,10) = (SELECT SUBSTR(Cnpj,1,10) FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Chktodas_Click()
    If Chktodas.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
End Sub
Private Sub ChkCancDesc_Click()
    If ChkCancDesc.Value = 1 Then
        CancDesc = True
    Else
        CancDesc = False
    End If
End Sub
Private Sub ChkSqldr_Click()
    If ChkSqldr.Value = Checked Then
       LblCommit.Visible = False
       TxtCommit.Visible = False
    Else
       LblCommit.Visible = True
       TxtCommit.Visible = True
    End If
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
    NCpo = NCpo + 1: Cpo(NCpo) = "FuncaoDiretor": CpoTxt(NCpo) = TxtQualificacaoDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualifCodDiretor": CpoTxt(NCpo) = TxtQualificacaoCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcUf": CpoTxt(NCpo) = MNull(TblConsContador("CrcUf")): CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcValidade": CpoTxt(NCpo) = MNull(TblConsContador("CrcValidade")): CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sequencial": CpoTxt(NCpo) = MNull(TblConsContador("Sequencial")): CpoMas(NCpo) = "A50"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    SQL = "DELETE ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    SQL = "INSERT INTO ContContador(" + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            SQL = SQL + Cpo(A)
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + "VALUES( " + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                SQL = SQL + MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
            End If
            If Left(CpoMas(A), 1) = "A" Then
                SQL = SQL + MSqlStr(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
            End If
            If CpoMas(A) = "##/##/####" Then
                SQL = SQL + MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
            End If
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub OptFinalidade_Click(Index As Integer)
    If Index = 0 Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
        TxtRecibo.SetFocus
    End If
End Sub
Private Sub TxtRecibo_GotFocus()
    TxtRecibo.SelStart = 0
    TxtRecibo.SelLength = Len(TxtRecibo)
    TxtRecibo.BackColor = &H80000016
End Sub
Private Sub TxtRecibo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecibo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecibo_LostFocus()
    TxtRecibo.BackColor = &H80000005
    If (Len(TxtRecibo) <> "41") Then
     MsgBox "Número do recibo não possui 41 dígitos, favor revisar.", vbExclamation, "Atenção !!!"
     TxtRecibo.SetFocus
    End If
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
    Cpf = ""
    For A = 1 To Len(TxtCnpjCpf)
        If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
            Cpf = Cpf + Mid(TxtCnpjCpf, A, 1)
        End If
    Next A
    Cpf = Right(String(11, "0") + Cpf, 11)
    TxtCnpjCpf = Cpf
    GetCgcCpf = TxtCnpjCpf
    MsgInvCgcCpf = True
    ValidarCgcCpf
    If InvCgcCpf = True Then
        TxtCnpjCpf.SetFocus
        Exit Sub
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
        TxtDataInicio = CStr(TblWorkEmp("Data"))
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
        TxtDataInicio = MFormat(TxtDataInicio, "##/##/####")
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = CStr(TblWorkEmp("Data"))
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
        TxtDataTermino = MFormat(TxtDataTermino, "##/##/####")
    End If
End Sub
Private Sub TxtCommit_GotFocus()
    TxtCommit.SelStart = 0
    TxtCommit.SelLength = Len(TxtCommit)
    TxtCommit.BackColor = &H80000016
End Sub
Private Sub TxtCommit_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCommit_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCommit_LostFocus()
    TxtCommit.BackColor = &H80000005
    If Len(TxtCommit) <> 0 Then
        TxtCommit = MFormat(TxtCommit, "99999#")
    End If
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
            MsgBox "Cep Não Cadastrado", vbExclamation, "Atenção !!!"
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
    Cpf = ""
    For A = 1 To Len(TxtCpfDiretor)
        If Mid(TxtCpfDiretor, A, 1) >= "0" And Mid(TxtCpfDiretor, A, 1) <= "9" Then
            Cpf = Cpf + Mid(TxtCpfDiretor, A, 1)
        End If
    Next A
    Cpf = Right(String(11, "0") + Cpf, 11)
    TxtCpfDiretor = Cpf
    GetCgcCpf = TxtCpfDiretor
    MsgInvCgcCpf = True
    ValidarCgcCpf
    If InvCgcCpf = True Then
        TxtCpfDiretor.SetFocus
        Exit Sub
    End If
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
Private Sub CmdEstorno_Click()
    Unload Me
    FrmLivSpedPisCofinsApurPis.Show
End Sub
Private Sub CmdCalcular_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
    End If
    '****************************************************************************************************************************
    Okk = False
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
           If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then Okk = True
        End If
    Next A
    '****************************************************************************************************************************
    If Okk = False Then
        Me.Hide
        MsgBox "Selecione a Empresa " + TblWorkEmp("Empresa"), vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 1 Then
       EmpresaConsolidada = TblWorkEmp("Empresa")
    Else
       EmpresaConsolidada = "00"
    End If
    '****************************************************************************************************************************
    Transfer = EmpresaConsolidada + " " + TxtDataInicio + " " + TxtDataTermino + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa")
    Close
    On Error Resume Next
    FrmLivSpedPisCofinsCalc.Show
End Sub
Private Sub CmdImpOK_Click(Index As Integer)
    '*****************************************************************************************************************************
    If TabelaExiste("T" + UsuarioCodigo + "_AuditorContribuicoes") = False And Desenvolvimento = False Then
        Me.Hide
        MsgBox "Passe Auditor para eliminar possiveis erros", vbExclamation, "Atenção !!!"
        Unload Me
        FrmLivAuditorSpedPisCofins.Show
        Exit Sub
    End If
    '*****************************************************************************************************************************
    If OptFinalidade(1) = True And TxtRecibo = "" Then
        '*************************************************************************************************************************
        Me.Hide
        MsgBox "Informe o Número do Recibo", vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
        '*************************************************************************************************************************
    End If
    If Index = 0 Then
        If PLstCount(ListaEmpresa) = 0 Then
            Me.Hide
            MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
            Me.Show
            Exit Sub
        End If
        '*************************************************************************************************************************
        Okk = False
        For A = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(A) = True Then
                If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then Okk = True
            End If
        Next A
        If Okk = False Then
            Me.Hide
            MsgBox "Selecione a Empresa " + TblWorkEmp("Empresa"), vbInformation, "Atenção !!!"
            Me.Show
            Exit Sub
        End If
        Apuracao = True
    End If
    '****************************************************************************************************************************
    SQL = "SELECT ReduzIcmsM210,Cfop556 FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    ReduzIcmsM210 = MVal(TblConsEmpresa("ReduzIcmsM210"))
    Cfop556 = MVal(TblConsEmpresa("Cfop556"))
    Set TblConsEmpresa = Nothing
    '*****************************************************************************************************************************
    '********************************************* EMPRESA CONSOLIDADA ***********************************************************
    '*****************************************************************************************************************************
    If PLstCount(ListaEmpresa) > 1 Then
        EmpConsolidado = "00"
    Else
        EmpConsolidado = TblWorkEmp("Empresa")
    End If
    '*****************************************************************************************************************************
    EmpConsolidadoIn = PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa")
    '*****************************************************************************************************************************
    TabLivSpedPisCofinsApur = "LivSpedPisCofinsApur" + Format(TblWorkEmp("Data"), "MMYY")
    '*****************************************************************************************************************************
    SQL = " ALTER TABLE " + TabLivSpedPisCofinsApur + " ADD (CFOP VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Cst50 = False
    Cst53 = False
    '*****************************************************************************************************************************
    SQL = " SELECT I.CstPis FROM EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.CstPis BETWEEN '50' AND '53'" + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " GROUP BY I.CstPis"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("CstPis") = "50" Then Cst50 = True
            If TblCons("CstPis") = "53" Then Cst53 = True
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If Cst50 = True And Cst53 = True Then
        On Error Resume Next
        MsgBox "Existem Cst 50 e 53 !!!" + Chr(13) + Chr(13) + "Favor Analisar ..." + Chr(13) + Chr(13) + "NÃO CALCULADO", vbCritical, "Atenção"
        Unload Me
        Exit Sub
    End If
    '*****************************************************************************************************************************
    If Index = 1 Then
        If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
        Apuracao = False
        '*************************************************************************************************************************
        SQL = " SELECT DctfPis,DctfCofins FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        If MNull(TblCons("DctfPis")) = "" Or MNull(TblCons("DctfCofins")) = "" Then
            Me.Hide
            MsgBox "Cadastre Codigos da Dctf na Empresa", vbInformation, "Atenção !!!"
            Set TblCons = Nothing
            Unload Me
            FrmLivCadEmpresa.Show
            Exit Sub
        End If
    End If
    '*****************************************************************************************************************************
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    If Index = 2 Then
        If PLstCount(ListaEmpresa) = 0 Then
            Me.Hide
            MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
            Me.Show
            Exit Sub
        End If
        
        '****************************************************************************************************************************
        If PLstCount(ListaEmpresa) = 1 Then
           EmpresaConsolidada = TblWorkEmp("Empresa")
        Else
           EmpresaConsolidada = "00"
        End If
        '****************************************************************************************************************************
        
        Transfer = TxtDataInicio + " " + TxtDataTermino + " AND Empresa IN (" + MSqlStr(EmpresaConsolidada) + ")"
        Close
        On Error Resume Next
        FrmLivSpedPisCofinsRel.Show
        Unload Me
        Exit Sub
    End If
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
    End If
    If Index = 0 Or Index = 1 Then
        For EmpLoop = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(EmpLoop) = True Then
                EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
                SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
                If (TblConsLivEmpresa.EOF) Then
                    MsgBox "Apuração ou Geração do Arquivo Não Autorizado. " + Chr(13) + "Para a Empresa " + EmpresaBase + " não existe os dados fiscais! " + Chr(13) + "Cadastre e tente novamente.", vbInformation, "Atenção !!!"
                    Exit Sub
                End If
            End If
        Next EmpLoop
    End If
    '*****************************************************************************************************************************
    LayOutPresumido = False
    If CDate(TblWorkEmp("Data")) >= CDate("01/07/2012") Then
        LayOutPresumido = True
    End If
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    CmdImpOk(0).Enabled = False
    CmdImpOk(1).Enabled = False
    CmdImpOk(2).Enabled = False
    CmdCalcular.Enabled = False
    CmdTeste.Enabled = False
    CmdBusCam.Enabled = False
    GravarContador
    '*****************************************************************************************************************************
    If Index = 1 Then
        Transfer205 = UCase("GeraSped")
        On Error Resume Next
        FrmLivSpedPisCofins0205.Show
        Transfer205 = ""
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Dim Total                                                                       As Double
    Dim TotalST                                                                     As Double
    '*****************************************************************************************************************************
    '********************************************* EMPRESA ***********************************************************************
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
    Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
    Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
    If (TblConsEmpresaMun.EOF) Then
        ResMsg = MsgBox("O Cep da Empresa, nº " + TblConsEmpresa("Cep") + " está inconsistente e não foi identificado um código de município. Verifique o Cep!" + Chr(13) + Chr(13) + "Deseja continuar? Caso Sim possivelmente ocorrerá erro na validação do arquivo.", vbYesNo + vbQuestion + vbDefaultButton2)
        If ResMsg = 7 Then
            Me.Show: DoEvents
            CmdImpOk(0).Enabled = True
            CmdImpOk(1).Enabled = True
            CmdImpOk(2).Enabled = True
            CmdCalcular.Enabled = True
            CmdTeste.Enabled = True
            CmdBusCam.Enabled = True
            Screen.MousePointer = 0
            Exit Sub
        Else
            CodigoMunicipio = ""
        End If
    Else
        CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
    End If
    Set TblConsEmpresaMun = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
    Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
    If (TblConsContadorMun.EOF) Then
        ResMsg = MsgBox("O Cep do Contador, nº " + TxtCep + " está inconsistente e não foi identificado um código de município. Verifique o Cep!" + Chr(13) + Chr(13) + "Deseja continuar? Caso Sim possivelmente ocorrerá erro na validação do arquivo.", vbYesNo + vbQuestion + vbDefaultButton2)
        If ResMsg = 7 Then
            Me.Show: DoEvents
            CmdImpOk(0).Enabled = True
            CmdImpOk(1).Enabled = True
            CmdImpOk(2).Enabled = True
            CmdCalcular.Enabled = True
            CmdTeste.Enabled = True
            CmdBusCam.Enabled = True
            Screen.MousePointer = 0
            Exit Sub
        Else
            CodigoMunicipioContador = ""
        End If
    Else
        CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
    End If
    Set TblConsContadorMun = Nothing
    '*****************************************************************************************************************************
    If Apuracao = False Then
        Open TxtArquivo For Output As #1
    Else
        LblCaminho.Visible = False
        TxtArquivo.Visible = False
        '*************************************************************************************************************************
        Arquivo.BeginTrans
        '*************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER TABLE " + UCase(TabLivSpedPisCofinsApur) + " NOLOGGING'; END;"
            AbreTabela.SqlSELECT (SQL)
            SQL = " SELECT DISTINCT INDEX_NAME FROM USER_IND_COLUMNS" + Chr(13)
            SQL = SQL + " WHERE TABLE_NAME ='" + UCase(TabLivSpedPisCofinsApur) + "'" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER INDEX " + TblCons("INDEX_NAME") + " NOLOGGING'; END;"
                    AbreTabela.SqlSELECT (SQL)
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            AbreTabela.SqlSELECT (SQL)
        End If
        '*************************************************************************************************************************
        SQL = " TRUNCATE TABLE " + UsuarioOracle + "." + TabLivSpedPisCofinsApur
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        Arquivo.CommitTrans
        '*************************************************************************************************************************
        If ChkSqldr.Value = 0 Then
           Arquivo.BeginTrans
        End If
        '*************************************************************************************************************************
        Termometro.Visible = True: LblLinha.Visible = True: LblEmp.Visible = True
        '*************************************************************************************************************************
        If ChkSqldr.Value = Checked Then
            Call SqlLdrExist
            Call SqlLdrCtl(CaminhoOracle, "" + TabLivSpedPisCofinsApur + "", "C:\LINNER\ControlLivSpedPisCofinsApur.Txt", 1, False)
        Else
            If UsuarioBanco = "ORACLE" Then
                Arquivo.BeginTrans
                TempoCommit = Timer
                SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER TABLE " + UCase(TabLivSpedPisCofinsApur) + " NOLOGGING'; END;"
                AbreTabela.SqlSELECT (SQL)
                SQL = " SELECT DISTINCT INDEX_NAME FROM USER_IND_COLUMNS" + Chr(13)
                SQL = SQL + " WHERE TABLE_NAME ='" + UCase(TabLivSpedPisCofinsApur) + "'" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TblCons.MoveFirst
                    While Not (TblCons.EOF)
                        SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER INDEX " + TblCons("INDEX_NAME") + " NOLOGGING'; END;"
                        AbreTabela.SqlSELECT (SQL)
                        TblCons.MoveNext
                    Wend
                End If
                Set TblCons = Nothing
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
    End If
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_AuditorContribuicoes"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If Apuracao = True Then
        LblSqlLdrReg = ""
        FraSqlldr.Visible = True
    End If
    Linha = 0
    LinhaAnalise = 0
    LinhaApu = 0
    '*****************************************************************************************************************************
    '********************************************* TOTALIZADOR *******************************************************************
    '*****************************************************************************************************************************
    R0 = 1
    R0000 = 0
    R0001 = 0
    R0100 = 0
    R0110 = 0
    R0111 = 0
    R0120 = 0
    R0140 = 0
    R0150 = 0
    R0190 = 0
    R0200 = 0
    R0205 = 0
    R0400 = 0
    R0450 = 0
    R0500 = 0
    R0600 = 0
    R0990 = 0
    '*****************************************************************************************************************************
    RA = 1
    RA001 = 0
    RA010 = 0
    RA100 = 0
    RA110 = 0
    RA170 = 0
    RA990 = 0
    '*****************************************************************************************************************************
    RC = 1
    RC001 = 0
    RC010 = 0
    RC100 = 0
    RC110 = 0
    RC111 = 0
    RC120 = 0
    RC170 = 0
    RC175 = 0
    RC180 = 0
    RC181 = 0
    RC185 = 0
    RC190 = 0
    RC191 = 0
    RC195 = 0
    RC400 = 0
    RC405 = 0
    RC481 = 0
    RC485 = 0
    RC489 = 0
    RC490 = 0
    RC491 = 0
    RC495 = 0
    RC500 = 0
    RC501 = 0
    RC505 = 0
    RC860 = 0
    RC870 = 0
    RC890 = 0
    RC990 = 0
    '*****************************************************************************************************************************
    RD = 1
    RD001 = 0
    RD010 = 0
    RD100 = 0
    RD101 = 0
    RD105 = 0
    RD200 = 0
    RD201 = 0
    RD205 = 0
    RD500 = 0
    RD501 = 0
    RD505 = 0
    RD990 = 0
    '*****************************************************************************************************************************
    RF = 1
    RF001 = 0
    RF010 = 0
    RF100 = 0
    RF120 = 0
    RF130 = 0
    RF150 = 0
    RF550 = 0
    RF600 = 0
    RF700 = 0
    RF800 = 0
    RF990 = 0
    '*****************************************************************************************************************************
    RM = 1
    RM001 = 0
    RM100 = 0
    RM105 = 0
    RM110 = 0
    RM115 = 0
    RM200 = 0
    RM205 = 0
    RM210 = 0
    RM215 = 0
    RM220 = 0
    RM225 = 0
    RM400 = 0
    RM410 = 0
    RM500 = 0
    RM505 = 0
    RM510 = 0
    RM515 = 0
    RM600 = 0
    RM605 = 0
    RM610 = 0
    RM615 = 0
    RM620 = 0
    RM625 = 0
    RM800 = 0
    RM810 = 0
    RM990 = 0
    '*****************************************************************************************************************************
    R1001 = 0
    R1010 = 0
    R1050 = 0
    R1100 = 0
    R1500 = 0
    R1900 = 0
    R1990 = 0
    R9001 = 0
    R9900 = 0
    R9990 = 0
    R9999 = 1
    '*****************************************************************************************************************************
    R1 = 1
    '*****************************************************************************************************************************
    R9 = 1
    '*****************************************************************************************************************************
    EmpresaBase = TblWorkEmp("Empresa")
    '*****************************************************************************************************************************
    On Error GoTo 0
    '*****************************************************************************************************************************
    '********************************************* DESENVOLVIMENTOQUICKACCESS ****************************************************
    '******************************************************************************************************************************
    Master = False
   'Master = True 'carai
    '******************************************************************************************************************************
    If Desenvolvimento = True And Master = True Then
         '*************************************************************************************************************************
        'Registro_0000
         '*************************************************************************************************************************
        'Registro_0001
         '*************************************************************************************************************************
        'Registro_0100
         '*************************************************************************************************************************
        'Registro_0110
         If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
            'Registro_0111
         End If
         '*************************************************************************************************************************
        'Registro_0120
         '*************************************************************************************************************************
         For EmpLoop = 0 To ListaEmpresa.ListCount - 1
             If ListaEmpresa.Selected(EmpLoop) = True Then
                 EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
                 LblEmp = "E:" + EmpresaBase
                 '*****************************************************************************************************************
                 '************************************* EMPRESA *******************************************************************
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
                 Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
                 Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsEmpresaMun.EOF) Then
                     CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipio = ""
                 End If
                 Set TblConsEmpresaMun = Nothing
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
                 Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
                 Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsContadorMun.EOF) Then
                     CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipioContador = ""
                 End If
                 Set TblConsContadorMun = Nothing
                ''*****************************************************************************************************************
                'Registro_0140 'Hieraquia 2
                ''*****************************************************************************************************************
                'Registro_0150 'Hieraquia 3
                ''*****************************************************************************************************************
                'Registro_0190 'Hieraquia 3
                 '*****************************************************************************************************************
                'Registro_0200 'Hieraquia 3
                 '*****************************************************************************************************************
                'Registro_0400 'Hieraquia 3
                 '*****************************************************************************************************************
                'Registro_0450 'Hieraquia 3
                 '*****************************************************************************************************************
             End If
         Next EmpLoop
         '*************************************************************************************************************************
''''         Registro_0500
''''         '*************************************************************************************************************************
''''         Registro_0990
''''         '*************************************************************************************************************************
''''         Registro_A001
''''         '*************************************************************************************************************************
''''         For EmpLoop = 0 To ListaEmpresa.ListCount - 1
''''             If ListaEmpresa.Selected(EmpLoop) = True Then
''''                 EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
''''                 LblEmp = "E:" + EmpresaBase
''''                 '*****************************************************************************************************************
''''                 '************************************* EMPRESA *******************************************************************
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
''''                 Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
''''                 Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
''''                 Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
''''                 Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
''''                 If Not (TblConsEmpresaMun.EOF) Then
''''                     CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
''''                 Else
''''                     CodigoMunicipio = ""
''''                 End If
''''                 Set TblConsEmpresaMun = Nothing
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
''''                 Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
''''                 Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
''''                 If Not (TblConsContadorMun.EOF) Then
''''                     CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
''''                 Else
''''                     CodigoMunicipioContador = ""
''''                 End If
''''                 Set TblConsContadorMun = Nothing
''''                 '*****************************************************************************************************************
''''                 Registro_A010
''''                 Registro_A100  'A110/A170
''''                 '*****************************************************************************************************************
''''             End If
''''         Next EmpLoop
''''         '*************************************************************************************************************************
''''         Registro_A990
''''         '*************************************************************************************************************************
''''         Registro_C001
''''         '*************************************************************************************************************************
         For EmpLoop = 0 To ListaEmpresa.ListCount - 1
             If ListaEmpresa.Selected(EmpLoop) = True Then
                 EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
                 LblEmp = "E:" + EmpresaBase
                 '*****************************************************************************************************************
                 '************************************* EMPRESA *******************************************************************
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
                 Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
                 Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsEmpresaMun.EOF) Then
                     CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipio = ""
                 End If
                 Set TblConsEmpresaMun = Nothing
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
                 Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
                 Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsContadorMun.EOF) Then
                     CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipioContador = ""
                 End If
                 Set TblConsContadorMun = Nothing
                 '*****************************************************************************************************************
                'Registro_C010
                 '*****************************************************************************************************************
                'Registro_C100       'C110/C111/C120/C170
                 '*****************************************************************************************************************
                 Registro_C100_Nfce  'C175
                 '*****************************************************************************************************************
                'Registro_C400     'C405/C481/C485/C489/C490/C491/C495
                 '*****************************************************************************************************************
                'Registro_C500     'C501/C505
                 '*****************************************************************************************************************
                'Registro_C860_Sat
                 '*****************************************************************************************************************
             End If
         Next EmpLoop
''''         '*************************************************************************************************************************
''''         EmpresaBase = TblWorkEmp("Empresa")
''''         '*************************************************************************************************************************
''''         Registro_C990
''''         '*************************************************************************************************************************
        'Registro_D001
         For EmpLoop = 0 To ListaEmpresa.ListCount - 1
             If ListaEmpresa.Selected(EmpLoop) = True Then
                 EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
                 LblEmp = "E:" + EmpresaBase
                 '*****************************************************************************************************************
                 '************************************* EMPRESA *******************************************************************
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
                 Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
                 Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
                 Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsEmpresaMun.EOF) Then
                     CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipio = ""
                 End If
                 Set TblConsEmpresaMun = Nothing
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
                 Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
                 '*****************************************************************************************************************
                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
                 Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
                 If Not (TblConsContadorMun.EOF) Then
                     CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
                 Else
                     CodigoMunicipioContador = ""
                 End If
                 Set TblConsContadorMun = Nothing
                 '*****************************************************************************************************************
                'Registro_D010
                 '*****************************************************************************************************************
                'Registro_D100  'D101/D105
                 '*****************************************************************************************************************
                'Registro_D200  'D201/D205
                 '*****************************************************************************************************************
                'Registro_D500  'D501/D505
                 '*****************************************************************************************************************
             End If
         Next EmpLoop
         '*************************************************************************************************************************
         EmpresaBase = TblWorkEmp("Empresa")
         '*************************************************************************************************************************
        'Registro_D990
''''         '*************************************************************************************************************************
''''         Registro_F001
''''         '*************************************************************************************************************************
''''         For EmpLoop = 0 To ListaEmpresa.ListCount - 1
''''             If ListaEmpresa.Selected(EmpLoop) = True Then
''''                 EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
''''                 LblEmp = "E:" + EmpresaBase
''''                 '*****************************************************************************************************************
''''                 '************************************* EMPRESA *******************************************************************
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
''''                 Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
''''                 Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
''''                 Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
''''                 Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
''''                 If Not (TblConsEmpresaMun.EOF) Then
''''                     CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
''''                 Else
''''                     CodigoMunicipio = ""
''''                 End If
''''                 Set TblConsEmpresaMun = Nothing
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
''''                 Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
''''                 '*****************************************************************************************************************
''''                 SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
''''                 Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
''''                 If Not (TblConsContadorMun.EOF) Then
''''                     CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
''''                 Else
''''                     CodigoMunicipioContador = ""
''''                 End If
''''                 Set TblConsContadorMun = Nothing
''''                 '*****************************************************************************************************************
''''                 Registro_F010
''''                 '*****************************************************************************************************************
''''                 Registro_F100
''''                 '*****************************************************************************************************************
''''                 Registro_F120
''''                 '*****************************************************************************************************************
''''                 Registro_F130
''''                 '*****************************************************************************************************************
''''                 Registro_F150
''''                 '*****************************************************************************************************************
''''                 If TblConsLivEmpresa("Lucropresumido") = "X" Then
''''                     Registro_F550
''''                 End If
''''                 '*****************************************************************************************************************
''''                 Registro_F600
''''                 '*****************************************************************************************************************
''''                 Registro_F700
''''                 '*****************************************************************************************************************
''''                 Registro_F800
''''                 '*****************************************************************************************************************
''''             End If
''''         Next EmpLoop
''''         '*************************************************************************************************************************
''''         EmpresaBase = TblWorkEmp("Empresa")
''''         '*************************************************************************************************************************
''''         Registro_F990
''''         '*************************************************************************************************************************
           If Apuracao = False Then
               '*********************************************************************************************************************
              'Registro_M001
               '*********************************************************************************************************************
              'Registro_M100
               '*********************************************************************************************************************
              'Registro_M200
               '*********************************************************************************************************************
              'Registro_M400
               '*********************************************************************************************************************
              'Registro_M500
               '*********************************************************************************************************************
              'Registro_M600
               '*********************************************************************************************************************
              'Registro_M800
               '*********************************************************************************************************************
              'Registro_M990
               '*********************************************************************************************************************
           End If
'         '*************************************************************************************************************************
'         Registro_1001
'         '*************************************************************************************************************************
'         Registro_1010
'         '*************************************************************************************************************************
'         Registro_1050
'         '*************************************************************************************************************************
'         Registro_1100
'         '*************************************************************************************************************************
'         Registro_1500
'         '*************************************************************************************************************************
'         If TblConsLivEmpresa("Lucropresumido") = "X" Then
'             Registro_1900
'         End If
'         '*************************************************************************************************************************
'         Registro_1990
'         '*************************************************************************************************************************
          Registro_9001 '9001/9900/9990/9999
'         '*************************************************************************************************************************
          Close
'         '*************************************************************************************************************************
          RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
'         '*************************************************************************************************************************
          If Apuracao = True Then
            If ChkSqldr.Value = 0 Then
               Arquivo.CommitTrans
            Else
               GoSub Finalizando
            End If
          End If
'         '*************************************************************************************************************************
          End
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Registro_0000
    '*****************************************************************************************************************************
    Registro_0001
    '*****************************************************************************************************************************
    Registro_0100
    '*****************************************************************************************************************************
    Registro_0110
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
        Registro_0111
    End If
    '*****************************************************************************************************************************
   'ON ERROR GOTO 0:Registro_0120
    '*****************************************************************************************************************************
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
            LblEmp = "E:" + EmpresaBase
            '*********************************************************************************************************************
            '************************************* EMPRESA ***********************************************************************
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
            Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
            Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaMun.EOF) Then
                CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
            Else
                CodigoMunicipio = ""
            End If
            Set TblConsEmpresaMun = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
            Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
            Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsContadorMun.EOF) Then
                CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
            Else
                CodigoMunicipioContador = ""
            End If
            Set TblConsContadorMun = Nothing
            '*********************************************************************************************************************
            Registro_0140 '                                                                                                                           'Hieraquia 2
            '*********************************************************************************************************************
            Registro_0150 '                                                                                                                           'Hieraquia 3
            '*********************************************************************************************************************
            Registro_0190 '                                                                                                                           'Hieraquia 3
            '*********************************************************************************************************************
            Registro_0200 '                                                                                                                           'Hieraquia 3
            '*********************************************************************************************************************
            Registro_0400 '                                                                                                                           'Hieraquia 3
            '*********************************************************************************************************************
            Registro_0450 '                                                                                                                           'Hieraquia 3
            '*********************************************************************************************************************
        End If
    Next EmpLoop
    '*****************************************************************************************************************************
    Registro_0500
    '*****************************************************************************************************************************
    Registro_0990
    '*****************************************************************************************************************************
    Registro_A001
    '*****************************************************************************************************************************
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
            LblEmp = "E:" + EmpresaBase
            '*********************************************************************************************************************
            '************************************* EMPRESA ***********************************************************************
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
            Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
            Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaMun.EOF) Then
                CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
            Else
                CodigoMunicipio = ""
            End If
            Set TblConsEmpresaMun = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
            Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
            Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsContadorMun.EOF) Then
                CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
            Else
                CodigoMunicipioContador = ""
            End If
            Set TblConsContadorMun = Nothing
            '*********************************************************************************************************************
            Registro_A010
            Registro_A100                                                                                                                            'A110/A170
            '*********************************************************************************************************************
        End If
    Next EmpLoop
    '*****************************************************************************************************************************
    Registro_A990
    '*****************************************************************************************************************************
    Registro_C001
    '*****************************************************************************************************************************
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
            LblEmp = "E:" + EmpresaBase
            '*********************************************************************************************************************
            '************************************* EMPRESA ***********************************************************************
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
            Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
            Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaMun.EOF) Then
                CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
            Else
                CodigoMunicipio = ""
            End If
            Set TblConsEmpresaMun = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
            Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
            Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsContadorMun.EOF) Then
                CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
            Else
                CodigoMunicipioContador = ""
            End If
            Set TblConsContadorMun = Nothing
            '*********************************************************************************************************************
            Registro_C010
            '*********************************************************************************************************************
            Registro_C100                                                                                                                            'C110/C111/C120/C170
            '*********************************************************************************************************************
            Registro_C100_Nfce                                                                                                                       'C175
            '*********************************************************************************************************************
            Registro_C400                                                                                                                            'C405/C481/C485/C489/C490/C491/C495
            '*********************************************************************************************************************
            Registro_C500                                                                                                                            'C501/C505
            '*********************************************************************************************************************
            Registro_C860_Sat
            '*********************************************************************************************************************
        End If
    Next EmpLoop
    '*****************************************************************************************************************************
    EmpresaBase = TblWorkEmp("Empresa")
    '*****************************************************************************************************************************
    Registro_C990
    '*****************************************************************************************************************************
    Registro_D001
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
            LblEmp = "E:" + EmpresaBase
            '*********************************************************************************************************************
            '************************************* EMPRESA ***********************************************************************
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
            Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
            Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaMun.EOF) Then
                CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
            Else
                CodigoMunicipio = ""
            End If
            Set TblConsEmpresaMun = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
            Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
            Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsContadorMun.EOF) Then
                CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
            Else
                CodigoMunicipioContador = ""
            End If
            Set TblConsContadorMun = Nothing
            '*********************************************************************************************************************
            Registro_D010
            '*********************************************************************************************************************
            Registro_D100                                                                                                                            'D101/D105
            '*********************************************************************************************************************
            Registro_D200                                                                                                                            'D201/D205
            '*********************************************************************************************************************
            Registro_D500                                                                                                                            'D501/D505
            '*********************************************************************************************************************
        End If
    Next EmpLoop
    '*****************************************************************************************************************************
    EmpresaBase = TblWorkEmp("Empresa")
    '*****************************************************************************************************************************
    Registro_D990
    '*****************************************************************************************************************************
    Registro_F001
    '*****************************************************************************************************************************
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            EmpresaBase = Left(ListaEmpresa.List(EmpLoop), 2)
            LblEmp = "E:" + EmpresaBase
            '*********************************************************************************************************************
            '************************************* EMPRESA ***********************************************************************
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
            Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
            Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsEmpresaCep("Nome")) + " AND UF = " + MSqlStr(TblConsEmpresaCep("UF"))
            Set TblConsEmpresaMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaMun.EOF) Then
                CodigoMunicipio = Replace(TblConsEmpresaMun("Codigo"), "-", "")
            Else
                CodigoMunicipio = ""
            End If
            Set TblConsEmpresaMun = Nothing
            '*********************************************************************************************************************
            SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
            Set TblConsContadorCep = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
            Set TblConsContadorMun = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsContadorMun.EOF) Then
                CodigoMunicipioContador = Replace(TblConsContadorMun("Codigo"), "-", "")
            Else
                CodigoMunicipioContador = ""
            End If
            Set TblConsContadorMun = Nothing
            '*********************************************************************************************************************
            Registro_F010
            '*********************************************************************************************************************
            Registro_F100
            '*********************************************************************************************************************
            Registro_F120
            '*********************************************************************************************************************
            Registro_F130
            '*********************************************************************************************************************
            Registro_F150
            '*********************************************************************************************************************
            If TblConsLivEmpresa("Lucropresumido") = "X" Then
                Registro_F550
            End If
            '*********************************************************************************************************************
            Registro_F600
            '*********************************************************************************************************************
            Registro_F700
            '*********************************************************************************************************************
            Registro_F800
            '*********************************************************************************************************************
        End If
    Next EmpLoop
    '*****************************************************************************************************************************
    EmpresaBase = TblWorkEmp("Empresa")
    '*****************************************************************************************************************************
    Registro_F990
    '*****************************************************************************************************************************
    If Apuracao = False Then
        '*************************************************************************************************************************
        Registro_M001
        '*************************************************************************************************************************
        Registro_M100
        '*************************************************************************************************************************
        Registro_M200
        '*************************************************************************************************************************
        Registro_M400
        '*************************************************************************************************************************
        Registro_M500
        '*************************************************************************************************************************
        Registro_M600
        '*************************************************************************************************************************
        Registro_M800
        '*************************************************************************************************************************
        Registro_M990
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Registro_1001
    '*****************************************************************************************************************************
    Registro_1010
    '*****************************************************************************************************************************
    Registro_1050
    '*****************************************************************************************************************************
    Registro_1100
    '*****************************************************************************************************************************
    Registro_1500
    '*****************************************************************************************************************************
    If TblConsLivEmpresa("Lucropresumido") = "X" Then
        Registro_1900
    End If
    '*****************************************************************************************************************************
    Registro_1990
    '*****************************************************************************************************************************
    Registro_9001                                                                                                                                    '9001/9900/9990/9999
    '*****************************************************************************************************************************
    If Apuracao = True Then
        '*************************************************************************************************************************
        FraSqlldr.Visible = False
        If ChkSqldr.Value = 0 Then
           Arquivo.CommitTrans
        End If
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
Finalizando:
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    Close
    CmdImpOk(0).Enabled = True
    CmdImpOk(1).Enabled = True
    CmdImpOk(2).Enabled = True
    CmdCalcular.Enabled = True
    CmdCalcular.Enabled = True
    CmdTeste.Enabled = True
    CmdBusCam.Enabled = True
    LblCaminho.Visible = True
    TxtArquivo.Visible = True
    Termometro.Visible = False: LblLinha.Visible = False: LblEmp.Visible = False
    LblMns.Caption = ""
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 1 Then
        EmpresaConsolidada = TblWorkEmp("Empresa")
    Else
        EmpresaConsolidada = "00"
    End If
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    If Apuracao = False Then
        RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
    Else
        Transfer = TxtDataInicio + " " + TxtDataTermino + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa")
        Close
        If ChkSqldr.Value = Checked Then
            Call SqlLdrExe("C:\LINNER\ControlLivSpedPisCofinsApur.Txt")
        End If
        On Error Resume Next
        '*************************************************************************************************************************
        Transfer = EmpresaConsolidada + " " + TxtDataInicio + " " + TxtDataTermino + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa")
        Close
        On Error Resume Next
        '*************************************************************************************************************************
        FraImprimir.Visible = False:  DoEvents
        '*************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '*************************************************************************************************************************
        FrmLivSpedPisCofinsCalc.Show
        '*************************************************************************************************************************
    End If
    Me.Show: DoEvents
    FraImprimir.Visible = True
End Sub
Private Sub Registro_0000()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0000 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0000 "
    LblMns.Caption = "REGISTRO 0000": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0000"; "|";                                                                                                       '01-TIPO
    If CDate(TblWorkEmp("Data")) <= CDate("30/06/2012") Then
        Print #1, "002"; "|";                                                                                                    '02-LAYOUT-VERSÃO-COD_VER
    End If
    If CDate(TblWorkEmp("Data")) >= CDate("01/07/2012") And CDate(TblWorkEmp("Data")) <= CDate("31/05/2018") Then
        Print #1, "003"; "|";
    End If
    If CDate(TblWorkEmp("Data")) >= CDate("01/06/2018") And CDate(TblWorkEmp("Data")) <= CDate("31/12/2018") Then
        Print #1, "004"; "|";
    End If
    If CDate(TblWorkEmp("Data")) >= CDate("01/01/2019") And CDate(TblWorkEmp("Data")) <= CDate("31/12/2019") Then
        Print #1, "005"; "|";
    End If
    If CDate(TblWorkEmp("Data")) >= CDate("01/01/2020") And CDate(TblWorkEmp("Data")) <= CDate("31/12/2030") Then
        Print #1, "006"; "|";
    End If
   'If CDate(TblWorkEmp("Data")) >= CDate("01/01/2022") And CDate(TblWorkEmp("Data")) <= CDate("31/12/2022") Then
   '    Print #1, "007"; "|";
   'End If
    If OptFinalidade(0).Value = True Then
        Print #1, "0"; "|";                                                                                                      '03-FINALIDADE 0 NORMAL/1 SUBSTITUTIVO
    ElseIf OptFinalidade(1).Value = True Then
        Print #1, "1"; "|";                                                                                                      '03-FINALIDADE 0 NORMAL/1 SUBSTITUTIVO
    End If
    Print #1, "|";                                                                                                               '04-SITUACAO ESPECIAL 0 ABERTURA 1 CISÃO 2 FUSÃO 3 INCORPORAÇÃO 4 ENCERRAMENTO
    If OptFinalidade(0).Value = True Then
        Print #1, "|";                                                                                                           '05-NUMERO REGISTRO QUANDO 1 SUBSTITUTIVO
    Else
        Print #1, TxtRecibo; "|";
    End If
    If ChkMesTodo.Value = 1 Then
        Print #1, Replace(MDataPri(TxtDataInicio), "/", ""); "|";                                                                '06-INICIO
    Else
        Print #1, Replace(TxtDataInicio, "/", ""); "|";                                                                          '06-INICIO
    End If
    If ChkMesTodo.Value = 1 Then
        Print #1, Replace(MDataUlt(TxtDataTermino), "/", ""); "|";                                                               '07-TERMINO
    Else
        Print #1, Replace(TxtDataTermino, "/", ""); "|";                                                                         '07-TERMINO
    End If
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '08-NOME
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '09-CNPJCPF
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '10-UF
    Print #1, CodigoMunicipio; "|";                                                                                              '11-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '12-SUFRAMA
    Print #1, "00"; "|";                                                                                                         '13-INDICADOR NATUREZA 00-SOC.EMPRESARIAL GERAL/01-COOP. /02-PIS-PASEP
    Print #1, "2"; "|"                                                                                                           '14-ATIVIDADE 0 INDUSTRIA/1 OUTROS
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0000 = R0000 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_0001()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0001 "
    LblMns.Caption = "REGISTRO 0001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0001"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|"                                                                                                           '02-DADOS INFORMATDOS 0 SIM/1 NÃO
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0001 = R0001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_0100()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0100 "
    LblMns.Caption = "REGISTRO 0100": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0100"; "|";                                                                                                       '01-TIPO
    Print #1, TxtContabilista; "|";                                                                                              '02-NOME CONTABILISTA
    Print #1, TxtCnpjCpf; "|";                                                                                                   '03-CPFCONTABILISTA
    Print #1, TxtCrc; "|";                                                                                                       '04-CRCCONTABILISTA
    Print #1, "|";                                                                                                               '05-CNPJESCRITORIO
    Print #1, TxtCep; "|";                                                                                                       '06-CEPCONTABILISTA
    Print #1, TxtEndereco; "|";                                                                                                  '07-EDEREÇOCONTABILISTA
    Print #1, TxtNumero; "|";                                                                                                    '08-NUMEROCONTABILISTA
    Print #1, TxtComplemento; "|";                                                                                               '09-COMPLEMENTOCONTABILISTA
    Print #1, TxtBairro; "|";                                                                                                    '10-BAIRROCONTABILISTA
    Print #1, TxtFone; "|";                                                                                                      '11-FONECONTABILISTA
    Print #1, TxtFax; "|";                                                                                                       '12-FAXCONTABILISTA
    Print #1, TxtEmail; "|";                                                                                                     '13-EMAILCONTABILISTA
    Print #1, CodigoMunicipioContador; "|"                                                                                       '14-COD.MUNICIPIO
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0100 = R0100 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_0110()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0110 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0110 "
    LblMns.Caption = "REGISTRO 0110": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0110"; "|";                                                                                                       '01-TIPO
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
       Print #1, "1"; "|";                                                                                                       '02-CODIGO INCIDENCIA TRIB
       If Cst50 = True Then
           Print #1, "1"; "|";                                                                                                   '03-CODIGO METODO APROPRIACAO
       Else
           Print #1, "2"; "|";                                                                                                   '03-CODIGO METODO APROPRIACAO
       End If
       Print #1, "1"; "|";                                                                                                       '04-CODIGO TIPO CONTRIBUICAO
       If LayOutPresumido = True Then
          Print #1, "|"                                                                                                          '05-REGIME DE COMPETÊNCIA-CONSOLIDADO NO F550
       Else
          Print #1,
       End If
    Else
       Print #1, "2"; "|";                                                                                                       '02-CODIGO INCIDENCIA TRIB
       Print #1, "|";                                                                                                            '03-CODIGO METODO APROPRIACAO
       Print #1, "1"; "|";                                                                                                       '04-CODIGO TIPO CONTRIBUICAO
       Print #1, "9"; "|"                                                                                                        '05-REGIME DE COMPETÊNCIA-CONSOLIDADO NO F550
    End If
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0110 = R0110 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_0111()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    If Cst50 = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0111 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0111 "
    LblMns.Caption = "0111-Receita Bruta": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT    * FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    '****************************************************************************************************************************
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons0111.EOF) Then
        TblCons0111.MoveFirst
        While Not (TblCons0111.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0111"; "|";                                                                                               '01-TIPO
            Print #1, Trim(PFormat(TblCons0111("RecBruNcumTribMi"), "9999999999#,##")); "|";                                     '02-REC. BRUTA NÃO-CUMULATIVA TRIBUTADA
            Print #1, Trim(PFormat(TblCons0111("RecBruNcumNtMi"), "9999999999#,##")); "|";                                       '03-REC. BRUTA NÃO-CUMULATIVA NÃO TRIB.
            Print #1, Trim(PFormat(TblCons0111("RecBruNcumExp"), "9999999999#,##")); "|";                                        '04-REC. BRUTA NÃO-CUMULATIVA EXPORTAÇÃO
            Print #1, Trim(PFormat(TblCons0111("RecBruCum"), "9999999999#,##")); "|";                                            '05-REC. BRUTA CUMULATIVA
            Print #1, Trim(PFormat(TblCons0111("RecBruToTal"), "9999999999#,##")); "|"                                           '06-REC. BRUTA TOTAL
            '********************************************************************************************************************
            TblCons0111.MoveNext
            R0 = R0 + 1
            R0111 = R0111 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0120()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    If Format(TblWorkEmp("data"), "MM") <> "12" Then Exit Sub
    DtIni = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
    Dtfim = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0120 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0120 "
    LblMns.Caption = "0120-Receita Bruta": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofins0120" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DtIni) + " AND " + MSqlDat(Dtfim) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    '****************************************************************************************************************************
    Set TblCons0120 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons0120.EOF) Then
        TblCons0120.MoveFirst
        While Not (TblCons0120.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0120"; "|";                                                                                               '01-TIPO
            Print #1, Trim(Format(TblCons0120("Data"), "MMYYYY")); "|";                                                          '02-MES_DISPENSA
            Print #1, MNull(TblCons0120("InfComplementar")); "|"                                                                 '03-INF.COMPLEMENTAR
            '********************************************************************************************************************
            TblCons0120.MoveNext
            R0 = R0 + 1
            R0120 = R0120 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblCons0120 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0140()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0140 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0140"
    LblMns.Caption = "REGISTRO 0140": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0140"; "|";                                                                                                       '01-TIPO
    Print #1, TblConsEmpresa("Codigo"); "|";                                                                                     '02-COD_ESTABELECIMENTO
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '03-NOME FANTASIA
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '04-CNPJCPF
    Print #1, TblConsEmpresaCep("UF"); "|";                                                                                      '05-UF
    If TblConsEmpresa("IE") <> "ISENTO" Then
        Print #1, TblConsEmpresa("IE"); "|";                                                                                     '06-IE
    Else
        Print #1, "|";
    End If
    Print #1, CodigoMunicipio; "|";                                                                                              '07-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '08-INSC. MUNICIPAL
    Print #1, "|"                                                                                                                '09-SUFRAMA
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0140 = R0140 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_0150()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0150 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0150 "
    LblMns.Caption = "REGISTRO 0150-Emitentes": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT *" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    '****************************************************************************************************************************
    If ChkGera(0).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** ESTGEMS **********************************************************************
        '************************************************************************************************************************
        SQL = SQL + "          SELECT   " + Chr(13)
        SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "          V.Razao AS Nome," + Chr(13)
        SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "          V.Numero AS Numero," + Chr(13)
        SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "          FROM   EstGems G,CadFornecedor V,Cep C,CodPessoas CP" + Chr(13)
        SQL = SQL + "          WHERE  G.DocumentoEmitente=V.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        If ChkTrib.Value = True Then
            SQL = SQL + "          AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "          AND    G.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "          AND    G.EmpresaEntrada=G.Empresa" + Chr(13)
        SQL = SQL + "          AND    SUBSTR(G.Cfop,2,3)NOT IN ('605','602')" + Chr(13)
        SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND    G.TipoGems IN ('1','2') AND   G.Cfop<>'9999'" + Chr(13)
        SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If ChkGera(1).Value = 1 Then
        '************************************************************************************************************************
        '***************************************** VENDAPEDIDO ******************************************************************
        '************************************************************************************************************************
        SQL = SQL + "          SELECT   " + Chr(13)
        SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "          V.NomeFat AS Nome," + Chr(13)
        SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "          V.Numero AS Numero," + Chr(13)
        SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "          FROM   " + TabelaDestinatario + " V,VendaPedido P,Cep C,CodPessoas CP" + Chr(13)
        SQL = SQL + "          WHERE  P.Destinatario=V.Codigo" + Chr(13)
        SQL = SQL + "          AND    P.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        SQL = SQL + "          AND    P.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "          AND    SUBSTR(P.Cfop,2,3)NOT IN ('605','602')" + Chr(13)
        SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "          AND    P.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND    P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "          AND    P.SituacaoDocFiscal NOT IN ('02','04')" + Chr(13)
        SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "          AND    CP.Tipo='DES'" + Chr(13)
        'If ChkGera(0).Value = 1 Then
        '    SQL = SQL + "          AND    NOT EXISTS" + Chr(13)
        '    SQL = SQL + "(SELECT    1" + Chr(13)
        '    SQL = SQL + "                    FROM   EstGems X" + Chr(13)
        '    SQL = SQL + "                    WHERE  X.DocumentoEmitente=V.Codigo" + Chr(13)
        '    SQL = SQL + "                    AND    X.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        '    SQL = SQL + "                    AND    X.TipoGems IN ('1','2') AND   X.Cfop<>'9999'" + Chr(13)
        '    SQL = SQL + "                    AND    X.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        '    If ChkTrib.Value = True Then
        '        SQL = SQL + "                    AND    X.IncidePisCofins IS NOT NULL" + Chr(13)
        '    End If
        '    SQL = SQL + "                    AND    X.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        '    SQL = SQL + "                  )" + Chr(13)
        'End If
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
        '***************************************** LIVCTE ***********************************************************************
        '************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + "        CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "        V.NomeFat AS Nome," + Chr(13)
        SQL = SQL + "        LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "        NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "        DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "        REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "        V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "        V.Numero AS Numero," + Chr(13)
        SQL = SQL + "        V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "        V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "        V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "        C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "        FROM   LivCte P," + TabelaDestinatario + " V,Cep C,CodPessoas CP" + Chr(13)
        SQL = SQL + "        WHERE  P.Participante=V.Codigo" + Chr(13)
        SQL = SQL + "        AND    P.Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "        AND    P.Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "        AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "        AND    CP.Tipo='DES'" + Chr(13)
        SQL = SQL + "        AND    P.Situacao <> '05'" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* CCCOPERADORA *****************************************************************
    '****************************************************************************************************************************
    SQL = SQL + "          SELECT   " + Chr(13)
    SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
    SQL = SQL + "          V.Razao AS Nome," + Chr(13)
    SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
    SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
    SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
    SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
    SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + "          V.Numero AS Numero," + Chr(13)
    SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
    SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
    SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
    SQL = SQL + "          FROM   CccOperadora G,CadFornecedor V,Cep C,CodPessoas CP" + Chr(13)
    SQL = SQL + "          WHERE  G.Fornecedor=V.Codigo" + Chr(13)
    SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
    SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
    SQL = SQL + "          AND    EXISTS(SELECT    1 FROM   CccCartao X WHERE  X.Operadora=G.Codigo " + Chr(13)
    SQL = SQL + "          AND    X.Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "          AND    X.Loja=" + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                     )" + Chr(13)
    SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
    SQL = SQL + Chr(13)
    '****************************************************************************************************************************
    If RegApur = "2" Then
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
        '***************************************** ENERGIA ELETRICA *************************************************************
        '************************************************************************************************************************
        SQL = SQL + "          SELECT   " + Chr(13)
        SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "          V.Razao AS Nome," + Chr(13)
        SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "          V.Numero AS Numero," + Chr(13)
        SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "          FROM   EstGems G,CadFornecedor V,Cep C,LivCadEmpresa E,CadTipoMovimento T,CodPessoas CP" + Chr(13)
        SQL = SQL + "          WHERE  G.DocumentoEmitente=V.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        If ChkTrib.Value = True Then
            SQL = SQL + "          AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "          AND    G.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "          AND    G.EmpresaEntrada=G.Empresa" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento=T.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Empresa=E.Codigo" + Chr(13)
        SQL = SQL + "          AND    T.EnergiaEletrica=" + MSqlStr("X") + Chr(13)
        SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND    G.TipoGems IN ('1','2') AND   G.Cfop<>'9999'" + Chr(13)
        SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
    End If
    '****************************************************************************************************************************
    If RegApur = "2" Then
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
        '***************************************** TRANSPORTE *******************************************************************
        '************************************************************************************************************************
        SQL = SQL + "          SELECT   " + Chr(13)
        SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "          V.Razao AS Nome," + Chr(13)
        SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "          V.Numero AS Numero," + Chr(13)
        SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "          FROM   EstGems G,CadFornecedor V,Cep C,LivCadEmpresa E,CadTipoMovimento T,CodPessoas CP" + Chr(13)
        SQL = SQL + "          WHERE  G.DocumentoEmitente=V.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        If ChkTrib.Value = True Then
            SQL = SQL + "          AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "          AND    G.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "          AND    G.EmpresaEntrada=G.Empresa" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento=T.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Empresa=E.Codigo" + Chr(13)
        SQL = SQL + "          AND    T.Transporte=" + MSqlStr("X") + Chr(13)
        SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND    G.TipoGems IN ('1','2') AND   G.Cfop<>'9999'" + Chr(13)
        SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
    End If
    '****************************************************************************************************************************
    If RegApur = "2" Then
        '************************************************************************************************************************
        SQL = SQL + Chr(13)
        SQL = SQL + "          UNION" + Chr(13)
        SQL = SQL + Chr(13)
        '************************************************************************************************************************
        '***************************************** TELECOMUNICACAO **************************************************************
        '************************************************************************************************************************
        SQL = SQL + "          SELECT   " + Chr(13)
        SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "          V.Razao AS Nome," + Chr(13)
        SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
        SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
        SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
        SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
        SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
        SQL = SQL + "          V.Numero AS Numero," + Chr(13)
        SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
        SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
        SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
        SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
        SQL = SQL + "          FROM   EstGems G,CadFornecedor V,Cep C,LivCadEmpresa E,CadTipoMovimento T,CodPessoas CP" + Chr(13)
        SQL = SQL + "          WHERE  G.DocumentoEmitente=V.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento IN (SELECT    Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
        If ChkTrib.Value = True Then
            SQL = SQL + "          AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "          AND    G.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "          AND    G.EmpresaEntrada=G.Empresa" + Chr(13)
        SQL = SQL + "          AND    G.TipoMovimento=T.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Empresa=E.Codigo" + Chr(13)
        SQL = SQL + "          AND    T.Telecomunicacao=" + MSqlStr("X") + Chr(13)
        SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
        SQL = SQL + "          AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND    G.TipoGems IN ('1','2') AND   G.Cfop<>'9999'" + Chr(13)
        SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
        SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + Chr(13)
    SQL = SQL + "          UNION" + Chr(13)
    SQL = SQL + Chr(13)
    '****************************************************************************************************************************
    '********************************************* F100 *************************************************************************
    '****************************************************************************************************************************
    SQL = SQL + "          SELECT   " + Chr(13)
    SQL = SQL + "          CP.Pessoas AS Referencia," + Chr(13)
    SQL = SQL + "          V.Razao AS Nome," + Chr(13)
    SQL = SQL + "          LPAD(REPLACE(REPLACE(REPLACE(V.CnpjCpf,'.',''),'-',''),'/',''),14,'0') AS CNPJCPF," + Chr(13)
    SQL = SQL + "          NVL(V.FisJur,'J')AS FisJur," + Chr(13)
    SQL = SQL + "          DECODE(V.IeRg,'ISENTO','',V.IeRg)AS IeRg," + Chr(13)
    SQL = SQL + "          REPLACE(V.CodMunicipio,'-','')AS CodigoMunicipio," + Chr(13)
    SQL = SQL + "          V.Endereco AS Endereco," + Chr(13)
    SQL = SQL + "          V.Numero AS Numero," + Chr(13)
    SQL = SQL + "          V.Bairro AS Bairro," + Chr(13)
    SQL = SQL + "          V.CodPais   AS Pais," + Chr(13)
    SQL = SQL + "          V.CodPais   AS PaisCep," + Chr(13)
    SQL = SQL + "          C.Codigo   AS Cep" + Chr(13)
    SQL = SQL + "          FROM   LivSpedPisCofinsF100 G,CadFornecedor V,Cep C,CodPessoas CP" + Chr(13)
    SQL = SQL + "          WHERE  G.Codigo=V.Codigo" + Chr(13)
    SQL = SQL + "          AND    G.Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "          AND    V.Cep=C.Codigo" + Chr(13)
    SQL = SQL + "          AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "          AND    V.Codigo=CP.Codigo" + Chr(13)
    SQL = SQL + "          AND    CP.Tipo='FOR'" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "        ) A" + Chr(13)
    SQL = SQL + " ORDER BY Referencia"
    '****************************************************************************************************************************
    Termometro.Visible = True: LblLinha.Visible = True: LblEmp.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons150.EOF) Then
        TblCons150.MoveFirst
        While Not (TblCons150.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0150"; "|";                                                                                                                    '01-Tipo
            Print #1, Trim(TblCons150("Referencia")); "|";
            Print #1, Trim(MChrDos(MNull(TblCons150("Nome")))); "|";                                                                                  '03-Nome
            If MVal(TblCons150("Pais")) = 0 Then
                Pais = TblCons150("PaisCep")
            Else
                Pais = TblCons150("Pais")
            End If
            Print #1, PFormat(MNull(Pais), "#####"); "|";                                                                                             '04-Cod.Pais
            If Pais <> "1058" Then
                Print #1, "|";                                                                                                                        '05-Cnpj
                Print #1, "|";                                                                                                                        '06-Cpf
                Print #1, "|";                                                                                                                        '07-IeRg
            Else
                If TblCons150("FisJur") = "J" Then
                    Print #1, MNull(TblCons150("CnpjCpf")); "|";                                                                                      '05-Cnpj
                    Print #1, "|";                                                                                                                    '06-Cpf
                    Print #1, MLimpaCpo(MNull(TblCons150("IeRg")), , True, , "D"); "|";                                                               '07-IeRg
                Else
                    Print #1, "|";                                                                                                                    '05-Cnpj
                    Print #1, Right(MNull(TblCons150("CnpjCpf")), 11); "|";                                                                           '06-Cpf
                    Print #1, "|";                                                                                                                    '07-IeRg
                End If
            End If
            If MVal(TblCons150("CodigoMunicipio")) = 0 Then
                SQL = "SELECT M.Codigo AS CodigoMunicipio FROM   CadMunicipio M,Cep C " + Chr(13)
                SQL = SQL + " WHERE  FC_CHRDOS(M.Nome) = FC_CHRDOS(C.Nome)" + Chr(13)
                SQL = SQL + " AND    M.Uf = C.Uf" + Chr(13)
                SQL = SQL + " AND    C.Codigo=" + MSqlStr(TblCons150("Cep")) + Chr(13)
                Set TblConsMun = AbreTabela.SqlSELECT(SQL)
                If TblConsMun.EOF Then
                    CodigoMunicipio = "0000000"
                Else
                    CodigoMunicipio = PFormat(TblConsMun("CodigoMunicipio"), "{#######}")
                End If
                Set TblConsMun = Nothing
            Else
                CodigoMunicipio = TblCons150("CodigoMunicipio")
            End If
            Print #1, MNull(CodigoMunicipio); "|";                                                                                                    '08-Cod.Municipio
            Print #1, "|";                                                                                                                            '09-SUFraMa
            Print #1, MNull(TblCons150("Endereco")); "|";                                                                                             '10-ENDEreço
            Print #1, MNull(TblCons150("Numero")); "|";                                                                                               '11-Numero
            Print #1, "|";                                                                                                                            '12-ComPlemento
            Print #1, MNull(TblCons150("Bairro")); "|"                                                                                                '13-Bairro
            '********************************************************************************************************************
            R0 = R0 + 1
            R0150 = R0150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons150.MoveNext
        Wend
    End If
    Set TblCons150 = Nothing
End Sub
Private Sub Registro_0190()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0190 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0190 "
    LblMns.Caption = "REGISTRO 0190-Unidades": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Unidade" + Chr(13)
    SQL = SQL + " FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (" + Chr(13)
    If ChkGera(0).Value = 1 Then
        SQL = SQL + "                  SELECT    I.Produto FROM EstGems G,EstGemsItem I,CadTipoMovimento T" + Chr(13)
        SQL = SQL + "                  WHERE  G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                  AND    G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                  AND    G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        If ChkTrib.Value = True Then
           SQL = SQL + "                  AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "                  AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + "                  AND    G.Empresa = G.EmpresaEntrada" + Chr(13)
        SQL = SQL + "                  AND    SUBSTR(G.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
        SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
        SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "                  AND    'X' NOT IN (NVL(T.EnergiaEletrica,'N'),NVL(T.Transporte,'N'),NVL(T.TeleComunicacao,'N'))" + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
    End If
    If ChkGera(1).Value = 1 Then
         SQL = SQL + "                  SELECT    I.Produto FROM VendaPedido P,VendaPedidoItem I" + Chr(13)
         SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
         SQL = SQL + "                  AND    P.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'         If ChkTrib.Value = True Then
'            SQL = SQL + "                  AND    P.IncidePisCofins IS NOT NULL" + Chr(13)
'         End If
         SQL = SQL + "                  AND    P.EntSai = 'S'" + Chr(13)
         SQL = SQL + "                  AND    SUBSTR(P.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
         SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
         SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
         'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
         SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
        'SQL = SQL + "                  AND    P.CHAVENFE IS NULL" + Chr(13)
         SQL = SQL + "                  UNION" + Chr(13)
    End If
    If ChkGera(2).Value = 1 Then
            SQL = SQL + "                  SELECT    I.Produto FROM VendaEcf P,VendaEcfItem I" + Chr(13)
            SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + "                  UNION" + Chr(13)
            SQL = SQL + "                  SELECT    I.Produto FROM VendaEcf P,VendaEcfCupomItem I" + Chr(13)
            SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + "                  AND    I.Total > " + MSqlNum("0") + Chr(13)
            'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + "                  UNION" + Chr(13)
            SQL = SQL + "                  SELECT    I.Produto FROM VendaEcf P,VendaEcfProd I" + Chr(13)
            SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
            SQL = SQL + "                  UNION" + Chr(13)
    End If
'    SQL = SQL + "                  SELECT    I.Produto FROM LivEstInv P,LivEstInvItem I" + Chr(13)
'    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
'    SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
'    SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
'    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT    I.Produto FROM LivSpedPisCofinsF100 I" + Chr(13)
    SQL = SQL + "                  WHERE  I.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    I.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " GROUP BY Unidade"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons190 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons190.EOF) Then
        TblCons190.MoveFirst
        While Not (TblCons190.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            If MNull(TblCons190("Unidade")) <> "" Then
            
                SQL = " SELECT Nome FROM CadProdutoUnidade" + Chr(13)
                SQL = SQL + "  WHERE Codigo = " + MSqlStr(MNull(TblCons190("Unidade")))
                Set TblConsUnidade = AbreTabela.SqlSELECT(SQL)
                Print #1, "|";
                Print #1, "0190"; "|";                                                                                               'TIPO
                Print #1, MNull(TblCons190("Unidade")); "|";                                                                         'UNIDADE
                Print #1, MNull(TblConsUnidade("Nome")); "|"                                                                         'NOME
                Set TblConsUnidade = Nothing
            
                R0 = R0 + 1
                R0190 = R0190 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
            TblCons190.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons190 = Nothing
End Sub
Private Sub Registro_0200()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0200 "
    LblMns.Caption = "REGISTRO 0200-Produtos": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT    * FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (" + Chr(13)
    If ChkGera(0).Value = 1 Then
         SQL = SQL + "                  SELECT    I.Produto FROM EstGems G,EstGemsItem I, CadTipoMovimento T" + Chr(13)
         SQL = SQL + "                  WHERE  G.Registro = I.Registro" + Chr(13)
         SQL = SQL + "                  AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
         SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
         'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
         SQL = SQL + "                  AND    G.EmpresaEntrada = G.Empresa" + Chr(13)
         SQL = SQL + "                  AND    G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
         If ChkTrib.Value = True Then
            SQL = SQL + "                  AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
         End If
         SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
         SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
         SQL = SQL + "                  AND    SUBSTR(G.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
        'SQL = SQL + "                  AND    NOT (G.ProprioTerceiros = 'P' AND G.DocumentoEspecie = 'FE')" + Chr(13)
         SQL = SQL + "                  AND    I.Total > 0 " + Chr(13)
         SQL = SQL + "                  AND    T.Codigo = G.TipoMovimento" + Chr(13)
         SQL = SQL + "                  AND    T.EnergiaEletrica IS NULL " + Chr(13)
         SQL = SQL + "                  AND    T.Transporte IS NULL " + Chr(13)
         SQL = SQL + "                  AND    T.Telecomunicacao IS NULL " + Chr(13)
         SQL = SQL + "                  AND    T.IncidentePisCofins = " + MSqlStr("X") + Chr(13)
         SQL = SQL + "                  UNION" + Chr(13)
    End If
    If ChkGera(1).Value = 1 Then
        SQL = SQL + "                  SELECT    I.Produto FROM VendaPedido P,VendaPedidoItem I" + Chr(13)
        SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                  AND    P.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'        If ChkTrib.Value = True Then
'            SQL = SQL + "                  AND    P.IncidePisCofins IS NOT NULL" + Chr(13)
'        End If
        SQL = SQL + "                  AND    P.EntSai = 'S'" + Chr(13)
        SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    SUBSTR(P.Cfop,2,3) NOT IN ('605', '602') " + Chr(13)
        SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
        'SQL = SQL + "                  AND    P.CHAVENFE IS NOT NULL" + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
    End If
    If ChkGera(2).Value = 1 Then
        SQL = SQL + "                  SELECT    I.Produto FROM VendaEcf P,VendaEcfProd I" + Chr(13)
        SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
        SQL = SQL + "                  SELECT    I.Produto FROM VendaEcf P,VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                  AND    I.Total > " + MSqlNum("0") + Chr(13)
        'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
    End If
'    SQL = SQL + "                  SELECT    I.Produto FROM LivEstInv P,LivEstInvItem I" + Chr(13)
'    SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
'    SQL = SQL + "                  AND    P.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
'    SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
'    SQL = SQL + "                  AND    I.Quantidade > 0 " + Chr(13)
'    SQL = SQL + "                  AND    I.Total > 0 " + Chr(13)
'    SQL = SQL + "                  UNION" + Chr(13)
    SQL = SQL + "                  SELECT    I.Produto FROM LivSpedPisCofinsF100 I" + Chr(13)
    SQL = SQL + "                  WHERE  I.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND    I.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " AND Codigo <> '00000-0'"
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons200.EOF) Then
        TblCons200.MoveFirst
        While Not (TblCons200.EOF)
            Me.Caption = "Processando : REGISTRO 0200 "
            LblMns.Caption = "REGISTRO 0200-Produtos": DoEvents
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0200"; "|";                                                                                               '01-TIPO
            Print #1, TblCons200("Referencia"); "|";                                                                             '02-CODIGO
            Print #1, Trim(MChrDos(MNull(TblCons200("NomeComplementar")))); "|";                                                 '03-NOME
            If MVal(TblCons200("Ean")) = 0 And TblCons200("Dum14") <> 0 Then
               Print #1, MNull(TblCons200("Dum14")); "|";                                                                        '04-EAN/DUM14
            Else
               Print #1, MNull(TblCons200("Ean")); "|";
            End If
            Print #1, "|";                                                                                                       '05-CODIGO ANTERIOR
            Print #1, MNull(TblCons200("Unidade")); "|";                                                                         '06-UNIDADE
            Print #1, MNull(TblCons200("Atividade")); "|";                                                                       '07-COMERCIAL REVENDA
            Print #1, MNull(TblCons200("Dip")); "|";                                                                             '08-NCM
            Print #1, MNull(TblCons200("Excecao")); "|";                                                                                                     '09-COD.IPI NULO
            Print #1, Mid(TblCons200("Dip"), 1, 2); "|";                                                                         '10-COD_GEN
            Print #1, "|";                                                                                                       '11-COD_LST
            Print #1, Trim(PFormat(TblCons200("SintegraIcm"), "{99#,##}")); "|"                                                  '12-ALIQ_ICMS
            '********************************************************************************************************************
            R0 = R0 + 1
            R0200 = R0200 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            '********************************************* REGISTRO 0205 ********************************************************
            '********************************************************************************************************************
            'Me.Caption = "Processando : REGISTRO 0205 "
            'LblMns.Caption = "REGISTRO 0205-Alteração Produtos": DoEvents
            '********************************************************************************************************************
            If UsuarioBanco = "ORACLE" Then
                      SQL = " SELECT   Codigo, Trunc(DataInicial) AS DataInicial, Trunc(DataHora) AS Data,NomeAnterior AS  DescAnterior" + Chr(13)
                SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".Vi_Sl_Produtos_Alt_Geral" + Link + Chr(13)
                SQL = SQL + " WHERE (Codigo,TRUNC(DataHora),TO_CHAR(DataHora,'HH24:MI:SS')) IN (" + Chr(13)
                SQL = SQL + "                                                                   SELECT  Codigo,TRUNC(DataHora),MAX(TO_CHAR(DataHora,'HH24:MI:SS'))" + Chr(13)
                SQL = SQL + "                                                                   FROM " + CaminhoSistemaTerceiros + ".Vi_Sl_Produtos_Alt_Geral" + Link + Chr(13)
                SQL = SQL + "                                                                   WHERE DataHora BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + "                                                                   AND Codigo = " + MSqlStr(TblCons200("Referencia")) + Chr(13)
                SQL = SQL + "                                                                   GROUP BY Codigo,TRUNC(DataHora)" + Chr(13)
                SQL = SQL + "                                                                   )" + Chr(13)
            End If
            If UsuarioBanco = "PG" Then
                      SQL = " SELECT   Codigo,DataInicial, DataHora AS Data,NomeAnterior AS  DescAnterior" + Chr(13)
                SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".Vi_Sl_Produtos_Alt_Geral" + Link + Chr(13)
                SQL = SQL + " WHERE (Codigo,DataHora,TO_CHAR(DataHora,'HH24:MI:SS')) IN (" + Chr(13)
                SQL = SQL + "                                                                   SELECT  Codigo,DataHora,MAX(TO_CHAR(DataHora,'HH24:MI:SS'))" + Chr(13)
                SQL = SQL + "                                                                   FROM " + CaminhoSistemaTerceiros + ".Vi_Sl_Produtos_Alt_Geral" + Link + Chr(13)
                SQL = SQL + "                                                                   WHERE DataHora BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + "                                                                   AND Codigo = " + MSqlStr(TblCons200("Referencia")) + Chr(13)
                SQL = SQL + "                                                                   GROUP BY Codigo,DataHora" + Chr(13)
                SQL = SQL + "                                                            )" + Chr(13)
            End If
            '********************************************************************************************************************
            Set TblCons205 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons205.EOF) Then
                TblCons205.MoveFirst
                While Not (TblCons205.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1
                    DoEvents
                    '************************************************************************************************************
                    Print #1, "|";
                    Print #1, "0205"; "|";                                                                                               '01-TIPO
                    Print #1, Trim(MChrDos(MNull(TblCons205("DescAnterior")))); "|";                                                     '02-DESCANTERIOR
                    Print #1, Format(TblCons205("DataInicial"), "DDMMYYYY"); "|";                                                        '03-DATA INICIO
                    Print #1, Format(TblCons205("Data"), "DDMMYYYY"); "|";                                                               '04-DATA FIM
                    Print #1, MNull(TblCons200("Codigo")); "|"                                                                           '05-CODIGO
                    TblCons205.MoveNext
                    '************************************************************************************************************
                    R0 = R0 + 1
                    R0205 = R0205 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                Wend
            End If
            Set TblCons205 = Nothing
            TblCons200.MoveNext
        Wend
    End If
    Set TblCons200 = Nothing
End Sub
Private Sub Registro_0400()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0400 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0400 "
    LblMns.Caption = "REGISTRO 0400-TipoMovimento": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT    * FROM CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (" + Chr(13)
    If ChkGera(0).Value = 1 Then
        SQL = SQL + "                  SELECT    G.TipoMovimento FROM EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "                  WHERE  G.Registro = I.Registro" + Chr(13)
        'SQL = SQL + "                  AND    G.Registro = F.Registro" + Chr(13)
        SQL = SQL + "                  AND    G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        If ChkTrib.Value = True Then
            SQL = SQL + "                  AND    G.IncidePisCofins IS NOT NULL" + Chr(13)
        End If
        SQL = SQL + "                  AND    G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        'SQL = SQL + "                  " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + "                  AND    G.EmpresaEntrada = G.Empresa" + Chr(13)
        SQL = SQL + "                  AND    G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
        SQL = SQL + "                  AND    SUBSTR(G.Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
        SQL = SQL + "                  AND    G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "                  UNION" + Chr(13)
    End If
    If ChkGera(1).Value = 1 Then
        SQL = SQL + "                  SELECT    P.TipoMovimento FROM VendaPedido P,VendaPedidoItem I" + Chr(13)
        SQL = SQL + "                  WHERE  P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                  AND    P.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'        If ChkTrib.Value = True Then
'           SQL = SQL + "                  AND    P.IncidePisCofins IS NOT NULL" + Chr(13)
'        End If
        SQL = SQL + "                  AND    P.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "                  AND    P.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                  AND    P.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "                  AND    SUBSTR(P.Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
        SQL = SQL + "                  AND    P.Canceladook IS NULL" + Chr(13)
    End If
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND Transporte IS NULL" + Chr(13)
    SQL = SQL + " AND EnergiaEletrica IS NULL" + Chr(13)
    SQL = SQL + " AND Telecomunicacao IS NULL" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons400 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons400.EOF) Then
        TblCons400.MoveFirst
        While Not (TblCons400.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0400"; "|";                                                                                               '01-TIPO
            Print #1, TblCons400("Codigo"); "|";                                                                                 '02-CODICO
            Print #1, MNull(TblCons400("Nome")); "|"                                                                             '03-NOME
            TblCons400.MoveNext
            '********************************************************************************************************************
            R0 = R0 + 1
            R0400 = R0400 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblCons400 = Nothing
End Sub
Private Sub Registro_0450()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0450 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0450 "
    LblMns.Caption = "REGISTRO 0450-Obs.Fiscal": DoEvents
    '****************************************************************************************************************************
    If ChkGera(1).Value = 1 Then
        SQL = " SELECT    Registro,ObservacaoFiscal FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   ObservacaoFiscal IS NOT NULL"
        '****************************************************************************************************************************
        Termometro.Visible = True: LblLinha.Visible = True: LblEmp.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        DoEvents
        '****************************************************************************************************************************
        Set TblCons450 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons450.EOF) Then
            TblCons450.MoveFirst
            While Not (TblCons450.EOF)
                '********************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                DoEvents
                '********************************************************************************************************************
                Print #1, "|";
                Print #1, "0450"; "|";                                                                                               '01-TIPO
                Print #1, Right(TblCons450("Registro"), 6); "|";                                                                     '02-REGISTRO
                Print #1, Left(Replace(MNull(TblCons450("ObservacaoFiscal")), "|", " "), 255); "|"                                   '03-TEXTO
                TblCons450.MoveNext
                '********************************************************************************************************************
                R0 = R0 + 1
                R0450 = R0450 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            Wend
        End If
        Set TblCons450 = Nothing
    End If
End Sub
Private Sub Registro_0500()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* EMPRESA BASE *****************************************************************
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) > 1 Then
        SQL = "SELECT Cnpj FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsEmpBase = AbreTabela.SqlSELECT(SQL)
        CnpjBase = TblConsEmpBase("Cnpj")
        Set TblConsEmpBase = Nothing
    Else
        SQL = "SELECT Cnpj FROM CadEmpresa" + Chr(13)
        SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Codigo") + Chr(13)
        Set TblConsEmpBase = AbreTabela.SqlSELECT(SQL)
        CnpjBase = TblConsEmpBase("Cnpj")
        Set TblConsEmpBase = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0500 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0500 "
    LblMns.Caption = "REGISTRO 0500-Contas Contabeis": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE T" + UsuarioCodigo + "_Reg0500"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " (ContaContabil   VARCHAR2(20))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* A170-GEMS-CAMPO 17 ***********************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM EstGems G, CadTipoMovimento T," + Chr(13)
    SQL = SQL + " LivCfop L," + Chr(13)
    SQL = SQL + " EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
    SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* A170-VENDAPEDIDO-CAMPO 17 ****************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM VendaPedido v," + Chr(13)
    SQL = SQL + " VendaPedidoServ I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   v.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Cfop = L.Codigo" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C170-GEMS-CAMPO 37 ***********************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + " EstGemsItem I," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L," + Chr(13)
    SQL = SQL + " CadEmpresa E," + Chr(13)
    SQL = SQL + " CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + " AND   G.Registro IN (SELECT    Registro FROM EstGemsItem)" + Chr(13)
    SQL = SQL + " AND   G.Registro IN (SELECT    Registro FROM EstGemsFiscais)" + Chr(13)
    SQL = SQL + " " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C170-VENDAPEDIDO-CAMPO 37 ****************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM VendaPedido v," + Chr(13)
    SQL = SQL + " VendaPedidoItem I," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Quantidade >= 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '************************************************** C175-NFE-CAMPO 17 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM VendaEcf V,VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Total > " + MSqlNum("0") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C181/C185-NFE SAÍDAS-CAMPO 11/11 *********************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM  VendaPedido V," + Chr(13)
    SQL = SQL + " VendaPedidoItem I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C191/C195-NFE ENTRADAS-CAMPO 12/12 *******************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM  EstGems G," + Chr(13)
    SQL = SQL + " EstGemsItem I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C481/C485-ECFS CUPOM-CAMPO 10 ************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM VendaEcf V," + Chr(13)
    SQL = SQL + " VendaEcfCupom E," + Chr(13)
    SQL = SQL + " VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L," + Chr(13)
    SQL = SQL + " LivEcf F"
    SQL = SQL + " WHERE V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Registro = E.Registro" + Chr(13)
    SQL = SQL + " AND   E.Cupom = I.Cupom" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Empresa = F.Empresa" + Chr(13)
    SQL = SQL + " AND   V.Ecf = F.Ecf" + Chr(13)
    SQL = SQL + " AND   NVL(F.Tipo,' ')  NOT IN ('59','65')" + Chr(13)
    SQL = SQL + " AND   V.GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND   E.SITUACAO = " + MSqlStr("00") + Chr(13)
    SQL = SQL + " AND   I.Total > 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C501/C505-ENERGIA ELÉTRICA-CAMPO 08 ******************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + " EstGemsItem I,"
    SQL = SQL + " LivCadEmpresa E," + Chr(13)
    SQL = SQL + " CadTipoMovimento T," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica = " + MSqlStr("X") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* C870-SAT-CAMPO 14 ************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM VendaEcf V," + Chr(13)
    SQL = SQL + " VendaEcfCupom E," + Chr(13)
    SQL = SQL + " VendaEcfCupomItem I," + Chr(13)
    SQL = SQL + " CadProduto P," + Chr(13)
    SQL = SQL + " LivCfop L"
    SQL = SQL + " WHERE V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   V.Registro = E.Registro" + Chr(13)
    SQL = SQL + " AND   E.Cupom = I.Cupom" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   SUBSTR(LPAD(REPLACE(I.Serie,'-',''),20,'0'),12,9)  = I.Serie" + Chr(13)
    SQL = SQL + " AND   V.GerencialOk IS NULL" + Chr(13)
    SQL = SQL + " AND   E.Situacao =  '00'" + Chr(13)
    SQL = SQL + " AND   I.Total > 0" + Chr(13)
    SQL = SQL + " AND   I.Serie > '0'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* D100/D101/D105-TRANSPORTE-CAMPO 23/09/09 *************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM EstGems G,CadFornecedor F,CadTipoMovimento T," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.Transporte = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie IN ('CE','CT')" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* D200/D201/D205-TRANSPORTE-CAMPO 23/09/09 *************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM LivCte G," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE G.Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Situacao <> '05'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* D501/D505-TELECOMUNICAÇÃO-CAMPO 08/08 ****************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil " + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
           SQL = SQL + " L.ContaContabil AS ContaContabil " + Chr(13)
    End If
    SQL = SQL + " FROM EstGems G,CadFornecedor F,CadTipoMovimento T," + Chr(13)
    SQL = SQL + " LivCfop L" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* F100-DIVERSOS-CAMPO 17 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Conta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* F120-DIVERSOS-CAMPO 16 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Conta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF120" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* F130-DIVERSOS-CAMPO 19 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Conta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF130" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* F150-DIVERSOS-CAMPO 14 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Conta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF150" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* F550-DIVERSOS-CAMPO 15 *******************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Conta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF550" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M115-AJUSTE PIS CRÉDITOS-CAMPO 08 ********************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Cod_Cta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM110" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M215-AJUSTE ******************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " R1050_Conta AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM215" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M215Pr-AJUSTE PIS CRÉDITOS ***************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " Conta AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM215Pr" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M225-AJUSTE PIS DÉBITOS-CAMPO 08 *********************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Cod_Cta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM220" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M515-AJUSTE COFINS CRÉDITOS-CAMPO 08 *****************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Cod_Cta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M615-AJUSTE ******************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " R1050_Conta AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM615" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M615Pr-AJUSTE COFINS CRÉDITOS ************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " Conta AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM615Pr" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M625-AJUSTE COFINS DÉBITOS-CAMPO 08 ******************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(ContaContabil,Cod_Cta) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    If PLstCount(ListaEmpresa) = 1 Then
       SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    Else
       SQL = SQL + " AND   Empresa = '00'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M400/M410-APURAÇÃO-CAMPO 04 **************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(TRIM(Conta400),ContaContabil400) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivPisCofinsCtaContM" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(TRIM(Conta410),ContaContabil410) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivPisCofinsCtaContM" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M800/M810-APURAÇÃO-CAMPO 04 **************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
    SQL = SQL + " SELECT DISTINCT" + Chr(13)
    SQL = SQL + " NVL(TRIM(Conta800),ContaContabil800) AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM LivPisCofinsCtaContM" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* M1050 ************************************************************************
    '****************************************************************************************************************************
    '*************************************************************************************************************************
    SQL = " SELECT * FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*************************************************************************************************************************
    
    
    If EmpresaUF = "RS" And ChkTributadoC111 = True And ReduzIcmsM210 <> 0 Then
        If TblConsLivEmpresa("R1050") = "01" _
        Or TblConsLivEmpresa("R1050") = "02" _
        Or TblConsLivEmpresa("R1050") = "21" _
        Or TblConsLivEmpresa("R1050") = "41" _
        Or TblConsLivEmpresa("R1050") = "42" Then
            SQL = " INSERT INTO T" + UsuarioCodigo + "_Reg0500" + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(TblConsLivEmpresa("R1050_Conta")) + Chr(13)
            SQL = SQL + " FROM DUAL" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  Conta," + Chr(13)
    SQL = SQL + "  MAX(Classificacao) As Classificacao," + Chr(13)
    SQL = SQL + "  Inicial," + Chr(13)
    SQL = SQL + "  Final," + Chr(13)
    SQL = SQL + "  Ordem," + Chr(13)
    SQL = SQL + "  Tipo," + Chr(13)
    SQL = SQL + "  Superior," + Chr(13)
    SQL = SQL + "  Nivel," + Chr(13)
    SQL = SQL + "  Natureza," + Chr(13)
    SQL = SQL + "  MAX(Descricao) As Descricao" + Chr(13)
    SQL = SQL + "  FROM (" + Chr(13)
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.Conta,L.ContaContabil) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivCfop L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.ContaContabil = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.Conta,L.ContaContabil)" + Chr(13)
    
    ' --- F100
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Conta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsF100 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Conta)" + Chr(13)
    
    ' --- F120
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Conta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsF120 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Conta)" + Chr(13)
    
    ' --- F130
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Conta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsF130 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Conta)" + Chr(13)
    
    ' --- F150
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Conta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsF150 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Conta)" + Chr(13)
    
    ' --- F550
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Conta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsF550 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Conta)" + Chr(13)
    
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Cod_Cta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM110 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Cod_Cta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Cod_Cta)" + Chr(13)
    
    SQL = SQL + "        UNION" + Chr(13)
    
    
    SQL = SQL + "         SELECT DISTINCT" + Chr(13)
    SQL = SQL + "         L.R1050_Conta," + Chr(13)
    SQL = SQL + "         C.Classificacao," + Chr(13)
    SQL = SQL + "         C.Descricao," + Chr(13)
    SQL = SQL + "         C.Inicial," + Chr(13)
    SQL = SQL + "         C.Final," + Chr(13)
    SQL = SQL + "         C.Ordem," + Chr(13)
    SQL = SQL + "         C.Tipo," + Chr(13)
    SQL = SQL + "         C.Superior," + Chr(13)
    SQL = SQL + "         C.Nivel," + Chr(13)
    SQL = SQL + "         C.Natureza" + Chr(13)
    SQL = SQL + "         FROM  LivSpedPisCofinsM215 L," + Chr(13)
    SQL = SQL + "               ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "               T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "         WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "         AND   L.R1050_Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "         AND   R.ContaContabil = L.R1050_Conta" + Chr(13)
    
    SQL = SQL + "        UNION" + Chr(13)

    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        L.Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        C.Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM215Pr L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = L.Conta" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "         SELECT DISTINCT" + Chr(13)
    SQL = SQL + "         L.R1050_Conta," + Chr(13)
    SQL = SQL + "         C.Classificacao," + Chr(13)
    SQL = SQL + "         C.Descricao," + Chr(13)
    SQL = SQL + "         C.Inicial," + Chr(13)
    SQL = SQL + "         C.Final," + Chr(13)
    SQL = SQL + "         C.Ordem," + Chr(13)
    SQL = SQL + "         C.Tipo," + Chr(13)
    SQL = SQL + "         C.Superior," + Chr(13)
    SQL = SQL + "         C.Nivel," + Chr(13)
    SQL = SQL + "         C.Natureza" + Chr(13)
    SQL = SQL + "         FROM  LivSpedPisCofinsM615 L," + Chr(13)
    SQL = SQL + "               ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "               T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "         WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "         AND   L.R1050_Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "         AND   R.ContaContabil = L.R1050_Conta" + Chr(13)
    
    SQL = SQL + "        UNION" + Chr(13)

    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        L.Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        C.Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM615Pr L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Conta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = L.Conta" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Cod_Cta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM220 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Cod_Cta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Cod_Cta)" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Cod_Cta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM510 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Cod_Cta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Cod_Cta)" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(L.ContaContabil,L.Cod_Cta) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivSpedPisCofinsM620 L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   L.Cod_Cta = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.ContaContabil,L.Cod_Cta)" + Chr(13)
    If EmpresaUF = "RS" And ChkTributadoC111 = True And ReduzIcmsM210 <> 0 Then
        If TblConsLivEmpresa("R1050") = "01" _
        Or TblConsLivEmpresa("R1050") = "02" _
        Or TblConsLivEmpresa("R1050") = "21" _
        Or TblConsLivEmpresa("R1050") = "41" _
        Or TblConsLivEmpresa("R1050") = "42" Then
            SQL = SQL + "        UNION" + Chr(13)
            
            SQL = SQL + "        SELECT Classificacao As Conta," + Chr(13)
            SQL = SQL + "        Classificacao," + Chr(13)
            SQL = SQL + "        Descricao," + Chr(13)
            SQL = SQL + "        Inicial," + Chr(13)
            SQL = SQL + "        Final," + Chr(13)
            SQL = SQL + "        Ordem," + Chr(13)
            SQL = SQL + "        Tipo," + Chr(13)
            SQL = SQL + "        Superior," + Chr(13)
            SQL = SQL + "        Nivel," + Chr(13)
            SQL = SQL + "        Natureza" + Chr(13)
            SQL = SQL + "        FROM  ContSpedEcfPlano" + Chr(13)
            SQL = SQL + "        WHERE Classificacao = " + MSqlStr(TblConsLivEmpresa("R1050_Conta")) + Chr(13)
        End If
    End If
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(TRIM(Conta400),ContaContabil400) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao400,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivPisCofinsCtaContM L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.ContaContabil400 = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.Conta400,L.ContaContabil400)" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(TRIM(Conta410),ContaContabil410) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao410,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivPisCofinsCtaContM L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.ContaContabil410 = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.Conta410,L.ContaContabil410)" + Chr(13)
            
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(TRIM(Conta800),ContaContabil800) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao800,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivPisCofinsCtaContM L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.ContaContabil800 = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.Conta800,L.ContaContabil800)" + Chr(13)
        
    SQL = SQL + "        UNION" + Chr(13)
    
    SQL = SQL + "        SELECT DISTINCT" + Chr(13)
    SQL = SQL + "        NVL(TRIM(Conta810),ContaContabil810) As Conta," + Chr(13)
    SQL = SQL + "        C.Classificacao," + Chr(13)
    SQL = SQL + "        NVL(L.ContaDescricao810,C.Descricao) As Descricao," + Chr(13)
    SQL = SQL + "        C.Inicial," + Chr(13)
    SQL = SQL + "        C.Final," + Chr(13)
    SQL = SQL + "        C.Ordem," + Chr(13)
    SQL = SQL + "        C.Tipo," + Chr(13)
    SQL = SQL + "        C.Superior," + Chr(13)
    SQL = SQL + "        C.Nivel," + Chr(13)
    SQL = SQL + "        C.Natureza" + Chr(13)
    SQL = SQL + "        FROM  LivPisCofinsCtaContM L," + Chr(13)
    SQL = SQL + "              ContSpedEcfPlano C," + Chr(13)
    SQL = SQL + "              T" + UsuarioCodigo + "_Reg0500 R" + Chr(13)
    SQL = SQL + "        WHERE L.ContaContabil810 = C.Classificacao" + Chr(13)
    SQL = SQL + "        AND   R.ContaContabil = NVL(L.Conta810,L.ContaContabil810)" + Chr(13)
    SQL = SQL + "       ) A" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + "         Conta," + Chr(13)
    SQL = SQL + "         Inicial," + Chr(13)
    SQL = SQL + "         Final," + Chr(13)
    SQL = SQL + "         Ordem," + Chr(13)
    SQL = SQL + "         Tipo," + Chr(13)
    SQL = SQL + "         Superior," + Chr(13)
    SQL = SQL + "         Nivel," + Chr(13)
    SQL = SQL + "         Natureza" + Chr(13)
    SQL = SQL + " ORDER BY Conta" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True: LblLinha.Visible = True: LblEmp.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons500.EOF) Then
        TblCons500.MoveFirst
        While Not (TblCons500.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0500"; "|";                                                                                               '01-TIPO
            Print #1, Format(TxtDataInicio, "DDMMYYYY"); "|";                                                                    '02-DATA
            Print #1, TblCons500("Natureza"); "|";                                                                               '03-NATUREZA
            Print #1, TblCons500("Tipo"); "|";                                                                                   '04-TIPO
            Print #1, TblCons500("Nivel"); "|";                                                                                  '05-NIVEL
            Print #1, TblCons500("Conta"); "|";                                                                                  '06-CONTA
            Print #1, Left(TblCons500("Descricao"), 60); "|";                                                                    '07-DESCRICAO
            Print #1, TblCons500("Classificacao"); "|";                                                                          '08-CLASSIFICACAO REFERENCIAL
            Print #1, PFormat(CnpjBase, "{##############}"); "|"                                                                 '09-CNPJ_EST CNPJ DO ESTABELECIMENTO, NO CASO DA CONTA INFORMADA NO CAMPO COD_CTA SER ESPECÍFICA DE UM ESTABELECIMENTO.
            TblCons500.MoveNext
            '********************************************************************************************************************
            R0 = R0 + 1
            R0500 = R0500 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblCons500 = Nothing
End Sub
Private Sub Registro_0990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(R0); "|"                                                                                                      '02-QUANTIDADE BLOCO 0
    '****************************************************************************************************************************
    R0990 = R0990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_A001()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO A001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO A001 "
    LblMns.Caption = "REGISTRO A001": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "COUNT(G.Registro) AS ServicoGems" + Chr(13)
    SQL = SQL + " FROM EstGems G, CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
        SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
    SQL = SQL + " AND   G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    Set TblCons001 = AbreTabela.SqlSELECT(SQL)
    ServicoGems = TblCons001(0)
    Set TblCons001 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " COUNT(Registro) AS ServicoPedido" + Chr(13)
    SQL = SQL + " FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    Set TblCons001 = AbreTabela.SqlSELECT(SQL)
    ServicoPedido = TblCons001(0)
    Set TblCons001 = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "A001"; "|";                                                                                                       '01-TIPO
    If ServicoGems + ServicoPedido <> 0 Then
        Print #1, "0"; "|"                                                                                                       '02-DADOS INFORMATDOS 0 SIM/1 NÃO
    Else
        Print #1, "1"; "|"
    End If
    '****************************************************************************************************************************
    RA = RA + 1
    RA001 = RA001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_A010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO A010 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    
    Me.Caption = "Processando : REGISTRO A010 "
    LblMns.Caption = "REGISTRO A010": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT   " + Chr(13)
    SQL = SQL + "COUNT(G.Registro) AS ServicoGems" + Chr(13)
    SQL = SQL + " FROM EstGems G, CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
    SQL = SQL + " AND   G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    Set TblCons001 = AbreTabela.SqlSELECT(SQL)
    ServicoGems = TblCons001(0)
    Set TblCons001 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT   " + Chr(13)
    SQL = SQL + " COUNT(Registro) AS ServicoPedido" + Chr(13)
    SQL = SQL + " FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'    If ChkTrib.Value = True Then
'       SQL = SQL + " AND   IncidePisCofins IS NOT NULL" + Chr(13)
'    End If
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    Set TblCons001 = AbreTabela.SqlSELECT(SQL)
    ServicoPedido = TblCons001(0)
    Set TblCons001 = Nothing
    '***************************
    If ServicoGems + ServicoPedido <> 0 Then
        Print #1, "|";
        Print #1, "A010"; "|";                                                                                                   '01-TIPO
        Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|"                                                       '02-CNPJCPF
        '****************************************************************************************************************************
        RA = RA + 1
        RA010 = RA010 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
End Sub
Private Sub Registro_A100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO A100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO A100 "
    LblMns.Caption = "REGISTRO A100-Gems": DoEvents
    '****************************************************************************************************************************
    SQL = ""
    SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " G.DocumentoEmitente," + Chr(13)
    SQL = SQL + " G.DocumentoEspecie," + Chr(13)
    SQL = SQL + " G.DocumentoSerie," + Chr(13)
    SQL = SQL + " G.Documento," + Chr(13)
    SQL = SQL + " G.ChaveNFe," + Chr(13)
    SQL = SQL + " G.IndPgto," + Chr(13)
    SQL = SQL + " G.DocumentoData," + Chr(13)
    SQL = SQL + " G.Data," + Chr(13)
    SQL = SQL + " G.RegFiscal," + Chr(13)
    SQL = SQL + " G.ValorContabil," + Chr(13)
    SQL = SQL + " G.PisRetFonte," + Chr(13)
    SQL = SQL + " G.CofinsRetFonte," + Chr(13)
    SQL = SQL + " SUM(S.ISS) AS ISS," + Chr(13)
    SQL = SQL + " G.Cfop," + Chr(13)
    SQL = SQL + " NVL(G.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + " NVL(G.DescontoItem,'0') AS DescontoItem," + Chr(13)
    SQL = SQL + " G.ValorTotal," + Chr(13)
    SQL = SQL + " G.DespAces," + Chr(13)
    SQL = SQL + " G.BaseIcms," + Chr(13)
    SQL = SQL + " G.Icms," + Chr(13)
    SQL = SQL + " G.IcmsSt," + Chr(13)
    SQL = SQL + " G.SegFrete," + Chr(13)
    SQL = SQL + " G.Ipi," + Chr(13)
    SQL = SQL + " NVL(G.BasePis,0) AS BasePis," + Chr(13)
    SQL = SQL + " NVL(G.BaseCofins,0) AS BaseCofins," + Chr(13)
    SQL = SQL + " NVL(G.ValorPis,0) AS ValorPis," + Chr(13)
    SQL = SQL + " NVL(G.ValorCofins,0) AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM EstGems G, EstgemsServ S, CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.REGISTRO = S.REGISTRO " + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
    SQL = SQL + " AND   G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    SQL = SQL + "GROUP BY G.Registro," + Chr(13)
    SQL = SQL + "         G.DocumentoEmitente," + Chr(13)
    SQL = SQL + "         G.DocumentoEspecie," + Chr(13)
    SQL = SQL + "         G.DocumentoSerie," + Chr(13)
    SQL = SQL + "         G.Documento," + Chr(13)
    SQL = SQL + "         G.ChaveNFe," + Chr(13)
    SQL = SQL + "         G.IndPgto," + Chr(13)
    SQL = SQL + "         G.DocumentoData," + Chr(13)
    SQL = SQL + "         G.Data," + Chr(13)
    SQL = SQL + "         G.RegFiscal," + Chr(13)
    SQL = SQL + "         G.ValorContabil," + Chr(13)
    SQL = SQL + "         G.PisRetFonte," + Chr(13)
    SQL = SQL + "         G.CofinsRetFonte," + Chr(13)
    SQL = SQL + "         G.Cfop," + Chr(13)
    SQL = SQL + "         NVL(G.Desconto,0)," + Chr(13)
    SQL = SQL + "         NVL(G.DescontoItem,'0')," + Chr(13)
    SQL = SQL + "         G.ValorTotal," + Chr(13)
    SQL = SQL + "         G.DespAces," + Chr(13)
    SQL = SQL + "         G.BaseIcms," + Chr(13)
    SQL = SQL + "         G.Icms," + Chr(13)
    SQL = SQL + "         G.IcmsSt," + Chr(13)
    SQL = SQL + "         G.SegFrete," + Chr(13)
    SQL = SQL + "         G.Ipi," + Chr(13)
    SQL = SQL + "         NVL(G.BasePis,0)," + Chr(13)
    SQL = SQL + "         NVL(G.BaseCofins,0)," + Chr(13)
    SQL = SQL + "         NVL(G.ValorPis,0)," + Chr(13)
    SQL = SQL + "         NVL(G.ValorCofins,0)" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
    SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
    SQL = SQL + " ORDER BY V.DocumentoData,V.Registro"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons100.EOF) Then
        TblCons100.MoveFirst
        While Not (TblCons100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
            Set TblConsulta = AbreTabela.SqlSELECT(SQL)
            CNPJLOJA = TblConsulta("Cnpj")
            Set TblConsulta = Nothing
            SQL = "SELECT CnpjCpf FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblCons100("DocumentoEmitente")) + Chr(13)
            Set TblConsulta = AbreTabela.SqlSELECT(SQL)
            CNPJDest = TblConsulta("CnpjCpf")
            Set TblConsulta = Nothing
            '********************************************************************************************************************
            PisBase = MVal(TblCons100("BasePis"))
            CofinsBase = MVal(TblCons100("BaseCofins"))
            PisImposto = MVal(TblCons100("ValorPis"))
            CofinsImposto = MVal(TblCons100("ValorCofins"))
            '********************************************************************************************************************
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "A100"; "|";                                                                                               '01-TIPO
                Print #1, "0"; "|";                                                                                                  '02- ENTRADA 1 SAIDA
                If CNPJLOJA = CNPJDest Then
                    Print #1, "0"; "|";                                                                                              '03-0 PROPRIA
                Else
                    Print #1, "1"; "|";                                                                                              '03-1 TERCEIROS
                End If
                Print #1, Trim(TblCons100("Referencia")); "|";                                                                       '04-CODIGO
                Print #1, "00"; "|";                                                                                                 '05-00 REGULAR 02 CANCELADO
                Print #1, MNull(TblCons100("DocumentoSerie")); "|";                                                                  '06-SERIE
                Print #1, "|";                                                                                                       '07-SUBSERIE
                Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                        '08-NUMERO NF
                Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                  '09-CHAVENFE
                Print #1, Format(TblCons100("DocumentoData"), "DDMMYYYY"); "|";                                                      '10-DOCUMENTODATA
                Print #1, Format(TblCons100("Data"), "DDMMYYYY"); "|";                                                               '11-DATAENTRADA
                Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                         '12-TOTAL NOTA
                Print #1, Trim(PFormat(TblCons100("IndPgto"), "#")); "|";                                                            '13-9/SEM PAGAMENTO 0/A VISTA 1/A PRAZO
                Print #1, Trim(PFormat((TblCons100("Desconto")), "9999999999#,##")); "|";                                            '14-DESCONTO
                '********************************************************************************************************************
                Print #1, Trim(PFormat(PisBase, "9999999999#,##")); "|";                                                              '15-PISBASE
                Print #1, Trim(PFormat(PisImposto, "9999999999#,##")); "|";                                                           '16-PIS
                Print #1, Trim(PFormat(CofinsBase, "9999999999#,##")); "|";                                                           '17-COFINSBASE
                Print #1, Trim(PFormat(CofinsImposto, "9999999999#,##")); "|";                                                        '18-COFINS
                '********************************************************************************************************************
                Print #1, Trim(PFormat(TblCons100("PisRetFonte"), "9999999999#,##")); "|";                                            '19-PISRETFONTE
                Print #1, Trim(PFormat(TblCons100("CofinsRetFonte"), "9999999999#,##")); "|";                                         '20-COFINSRETFONTE
                Print #1, Trim(PFormat(TblCons100("ISS"), "9999999999#,##")); "|"                                                     '21-ISS
            End If
            '********************************************************************************************************************
            '************************************* REGISTRO A170 ****************************************************************
            '********************************************************************************************************************
            Me.Caption = "Processando : REGISTRO A170 "
            LblMns.Caption = "REGISTRO A170-Gems Produtos": DoEvents
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " G.Registro AS Registro," + Chr(13)
            SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
            SQL = SQL + " G.Documento AS Nota," + Chr(13)
            SQL = SQL + " I.Produto AS Produto," + Chr(13)
            SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
            SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
            SQL = SQL + " I.Total AS Total," + Chr(13)
            SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
            SQL = SQL + " I.Cst AS Cst," + Chr(13)
            SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
            SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
            SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
            SQL = SQL + " I.AliquotaPis AS CreditoPisPer," + Chr(13)
            SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
            SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
            SQL = SQL + " I.AliquotaCofins AS CreditoCofinsPer," + Chr(13)
            SQL = SQL + " I.Cofins AS ValorCofins," + Chr(13)
            SQL = SQL + " NVL(L.CodBaseCred,'03') AS CodBaseCred," + Chr(13)
            SQL = SQL + " FC_NatRec(G.Empresa,I.Produto,G.DocumentoData) AS NatRec " + Chr(13)
            SQL = SQL + " FROM EstGems G," + Chr(13)
            SQL = SQL + " EstGemsItem I," + Chr(13)
            SQL = SQL + " CadProduto P," + Chr(13)
            SQL = SQL + " LivCfop L" + Chr(13)
            SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
              SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
            SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
            SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
            SQL = SQL + " ORDER BY G.DocumentoData,G.Registro,I.Sequencia" + Chr(13)
            '********************************************************************************************************************
            Set TblCons170 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons170.EOF) Then
                TblCons170.MoveFirst
                Sequencia = 0
                While Not (TblCons170.EOF)
                    If Apuracao = False Then
                        '************************************************************************************************************
                        Sequencia = Sequencia + 1
                        '************************************************************************************************************
                        Print #1, "|";
                        Print #1, "A170"; "|";                                                                                               '01-TIPO
                        Print #1, Trim(PFormat(Sequencia, "999999")); "|";                                                                   '02-SEQUENCIA
                        Print #1, Trim(TblCons170("Referencia")); "|";                                                                       '03-PRODUTO
                        Print #1, Trim(TblCons170("ProdutoNome")); "|";                                                                      '04-PRODUTONOME
                        Print #1, Trim(PFormat(TblCons170("Total"), "9999999999#,##")); "|";                                                 '05-VALORTOTAL
                        Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";                                              '06-DESCONTO
                        Print #1, Trim(PFormat(TblCons170("CodBaseCred"), "##")); "|";                                                       '07-PRODUTOSITUACAO 03-AQUISIÇÃO DE SERVIÇOS
                        Print #1, "0"; "|";                                                                                                  '08-OPERACAO MERCADO INTERNO
                        Print #1, MNull(Trim(TblCons170("CstPis"))); "|";                                                                    '09-SITUACAOPIS
                        Print #1, Trim(PFormat(TblCons170("PisBase"), "9999999999#,##")); "|";                                               '10-BASEPIS
                        Print #1, Trim(PFormat(MVal(TblCons170("CreditoPisPer")), "9999999999#,##")); "|";                                   '11-ALIQUOTAPIS
                        Print #1, Trim(PFormat(TblCons170("ValorPis"), "9999999999#,##")); "|";                                              '12-VALORPIS
                        Print #1, MNull(Trim(TblCons170("CstCofins"))); "|";                                                                 '13-SITUACAOCOFINS
                        Print #1, Trim(PFormat(TblCons170("CofinsBase"), "9999999999#,##")); "|";                                            '14-BASECOFINS
                        Print #1, Trim(PFormat(MVal(TblCons170("CreditoCofinsPer")), "9999999999#,##")); "|";                                '15-ALIQUOTACOFINS
                        Print #1, Trim(PFormat(TblCons170("ValorCofins"), "9999999999#,##")); "|";                                           '16-ValorCofins
                        Print #1, TblCons170("ContaContabil"); "|";                                                                          '17-ContaContabil
                        Print #1, "|"                                                                                                        '18-CENTRODECUSTO
                        '************************************************************************************************************
                        RA = RA + 1
                        RA170 = RA170 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        '************************************************************************************************************
                    End If
                    If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblCons100("Data")
                        ApCstPis = MNull(TblCons170("CstPis"))
                        ApCfop = MNull(TblCons170("Cfop"))
                        If ApCstPis = "" Then
                           MsgBox "Nota " + TblCons170("Nota") + ", está com CstPis/Cofins nulo no produto " + TblCons170("Produto"), vbExclamation, "Atenção !!!"
                        End If
                        ApAliqPis = MVal(TblCons170("CreditoPisPer"))
                        ApBasePis = TblCons170("PisBase")
                        If IsNull(ApBasePis) Then
                            MsgBox "Nao Passou o Calculo Produto : " + TblCons170("Produto") + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                        End If
                        ApPis = MVal(TblCons170("ValorPis"))
                        ApCstCofins = TblCons170("CstCofins")
                        If ApCstCofins = "" Then
                           MsgBox "CstCofins EstGemsItem Nulo Produto : " + TblCons170("Produto") + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção"
                        End If
                        ApAliqCofins = MVal(TblCons170("CreditoCofinsPer"))
                        ApBaseCofins = MVal(TblCons170("CofinsBase"))
                        ApCofins = MVal(TblCons170("ValorCofins"))
                        ApBaseCred = MNull(TblCons170("CodBaseCred"))
                        ApRegFiscal = TblCons100("RegFiscal")
                        ApNatRec = MNull(TblCons170("NatRec"))
                        If ApNatRec = "" Then
                           MsgBox "NatRec Nula Produto : " + TblCons170("Produto") + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                        End If
                        ApOrigem = "A170"
                        ApValorTrib = TblCons170("PisBase")
                        ApValorNaoTrib = TblCons170("Total") - TblCons170("PisBase")
                        If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                           ApCodCont = "01"
                        Else
                           ApCodCont = "51"
                        End If
                        ApTotal = TblCons170("Total")
                        ApSistema = TblCons100("Registro")
                        ApProduto = TblCons170("Referencia")
                        If Not (ApCstPis = "" Or ApCstCofins = "") Then
                            '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                            Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                            '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        End If
                    End If
                    '************************************************************************************************************
                    TblCons170.MoveNext
                    '************************************************************************************************************
                Wend
            End If
            Set TblCons170 = Nothing
            '********************************************************************************************************************
            TblCons100.MoveNext
            '********************************************************************************************************************
            If Apuracao = False Then
                RA = RA + 1
                RA100 = RA100 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons100 = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO A100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO A100 "
    LblMns.Caption = "REGISTRO A100-Pedidos": DoEvents
    '****************************************************************************************************************************
    SQL = ""
    SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Destinatario AS DocumentoEmitente," + Chr(13)
    SQL = SQL + " DECODE (ChaveNFe,Null,'NF','FE') AS DocumentoEspecie," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " CanceladoOk," + Chr(13)
    SQL = SQL + " Serie AS DocumentoSerie," + Chr(13)
    SQL = SQL + " Nota AS Documento," + Chr(13)
    SQL = SQL + " RegFiscal," + Chr(13)
    SQL = SQL + " ChaveNFe," + Chr(13)
    SQL = SQL + " IndPgto," + Chr(13)
    SQL = SQL + " DataPedido AS DocumentoData," + Chr(13)
    SQL = SQL + " DataMovimento AS Data," + Chr(13)
    SQL = SQL + " ValorContabil," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " NVL(Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + " NVL(DescontoItem,'0') AS DescontoItem," + Chr(13)
    SQL = SQL + " ValorTotal," + Chr(13)
    SQL = SQL + " SegFrete," + Chr(13)
    SQL = SQL + " DespAces," + Chr(13)
    SQL = SQL + " BaseIcms," + Chr(13)
    SQL = SQL + " Icms," + Chr(13)
    SQL = SQL + " IcmsSt," + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " Iss," + Chr(13)
    SQL = SQL + " NVL(ValorPis,0) AS ValorPis," + Chr(13)
    SQL = SQL + " NVL(ValorCofins,0) AS ValorCofins," + Chr(13)
    SQL = SQL + " SituacaoDocFiscal " + Chr(13)
    SQL = SQL + " FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + " AND   Registro IN(SELECT    Registro FROM VendaPedidoServ)" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
    SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
    SQL = SQL + " AND P.Tipo='DES'" + Chr(13)
    SQL = SQL + " ORDER BY V.Data,V.Registro"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons100.EOF) Then
        TblCons100.MoveFirst
        While Not (TblCons100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            PisImposto = MVal(TblCons100("ValorPis"))
            CofinsImposto = MVal(TblCons100("ValorCofins"))
            VrIss = MVal(TblCons100("Iss"))
            '********************************************************************************************************************
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "A100"; "|";                                                                                               '01-TIPO
                Print #1, "1"; "|";                                                                                                  '02-0 ENTRADA 1 SAIDA
                Print #1, "0"; "|";                                                                                                  '03-0 PROPRIA 1 TERAEIROS
                If MNull(TblCons100("SituacaoDocFiscal")) = "02" Or MNull(TblCons100("SituacaoDocFiscal")) = "04" Then
                    Print #1, "|";                                                                                                   '04-CODIGO
                    Print #1, "02"; "|";                                                                                             '05-00-NORMAL/02-CANCELADO/06-COMPLEMENTAR
                    Print #1, MNull(TblCons100("DocumentoSerie")); "|";                                                              '06-SERIE
                    Print #1, "|";                                                                                                   '07-SUBSERIE
                    Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                    '08-NUMERO NF
                    Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                              '09-CHAVENFE
                    Print #1, "|";                                                                                                   '10-DOCUMENTODATA
                    Print #1, "|";                                                                                                   '11-DATAENTRADA
                    Print #1, "|";                                                                                                   '12-TOTAL NOTA
                    Print #1, "|";                                                                                                   '13-A PRAZO
                    Print #1, "|";                                                                                                   '14-DESCONTO
                    Print #1, "|";                                                                                                   '15-BASEPIS
                    Print #1, "|";                                                                                                   '16-PIS
                    Print #1, "|";                                                                                                   '17-BASECOFINS
                    Print #1, "|";                                                                                                   '18-COFINS
                    Print #1, "|";                                                                                                   '19-PISRETIDO
                    Print #1, "|";                                                                                                   '20-COFINSRETIDO
                    Print #1, "|"                                                                                                    '21-ISS
                Else
                    Print #1, Trim(TblCons100("Referencia")); "|";                                                                   '04-CODIGO
                    Print #1, "00"; "|";                                                                                             '05-00-NORMAL/02-CANCELADO/06-COMPLEMENTAR
                    Print #1, MNull(TblCons100("DocumentoSerie")); "|";                                                              '06-SERIE
                    Print #1, "|";                                                                                                   '07-SUBSERIE
                    Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                    '08-NUMERO NF
                    Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                              '09-CHAVENFE
                    Print #1, Format(TblCons100("DocumentoData"), "DDMMYYYY"); "|";                                                  '10-DOCUMENTODATA
                    Print #1, Format(TblCons100("Data"), "DDMMYYYY"); "|";                                                           '11-DATAENTRADA
                    Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                     '12-TOTAL NOTA
                    Print #1, Trim(PFormat(TblCons100("IndPgto"), "#")); "|";                                                        '13-9/SEM PAGAMENTO 0/A VISTA 1/A PRAZO
                    Print #1, Trim(PFormat((TblCons100("Desconto")), "9999999999#,##")); "|";                                        '14-DESCONTO
                    Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                     '15-BASE PIS
                    Print #1, Trim(PFormat(PisImposto, "9999999999#,##")); "|";                                                      '16-PIS
                    Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                     '17-BASE COFINS
                    Print #1, Trim(PFormat(CofinsImposto, "9999999999#,##")); "|";                                                   '18-COFINS
                    Print #1, "0|";                                                                                                  '19-PISRETIDO
                    Print #1, "0|";                                                                                                  '20-COFINSRETIDO
                    Print #1, Trim(PFormat(VrIss, "9999999999#,##")); "|"                                                            '21-ISS
                End If
            End If
            '********************************************************************************************************************
            '************************************* REGISTRO A110 ****************************************************************
            '********************************************************************************************************************
            Me.Caption = "Processando : REGISTRO A110"
            LblMns.Caption = "REGISTRO A110-Obs.Fiscal": DoEvents
            '********************************************************************************************************************
            SQL = " SELECT Registro,ObservacaoFiscal FROM VendaPedido" + Chr(13)
            SQL = SQL + " WHERE Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
            Set TblCons110 = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If MNull(TblCons110("ObservacaoFiscal")) <> "" Then
                If Apuracao = False Then
                    Print #1, "|";
                    Print #1, "A110"; "|";                                                                                               '01-TIPO
                    Print #1, Right(TblCons110("Registro"), 6); "|";                                                                     '02-REGISTRO
                    Print #1, Mid(MNull(TblCons110("ObservacaoFiscal")), 256); "|"                                                       '03-TEXTO
                    '****************************************************************************************************************
                    RA = RA + 1
                    RA110 = RA110 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '****************************************************************************************************************
                End If
            End If
            Set TblCons110 = Nothing
            '********************************************************************************************************************
                Me.Caption = "Processando : REGISTRO A170 "
                LblMns.Caption = "REGISTRO A170-Pedido Produtos": DoEvents
                '********************************************************************************************************************
                AcSeq = ""
                '********************************************************************************************************************
                SQL = " SELECT   " + Chr(13)
                SQL = SQL + " V.Registro AS Registro," + Chr(13)
                SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                SQL = SQL + " V.Nota AS Nota," + Chr(13)
                SQL = SQL + " I.Produto AS Produto," + Chr(13)
                SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
                SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                SQL = SQL + " I.Total AS Total," + Chr(13)
                SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
                SQL = SQL + " PI.Cfop AS Cfop," + Chr(13)
                SQL = SQL + " '01' AS CstPis," + Chr(13)
                SQL = SQL + " '01' AS CstCofins," + Chr(13)
                SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                SQL = SQL + " DECODE (TRUNC(Decode(I.PisBase,0,0,round(i.Pis/I.PisBase*100,2))),1,1.65,0) AS CreditoPisPer," + Chr(13)
                SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
                SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                SQL = SQL + " DECODE (TRUNC(Decode(I.CofinsBase,0,0,round(i.Cofins/I.CofinsBase*100,2))),7,7.6,0) AS CreditoCofinsPer," + Chr(13)
                SQL = SQL + " I.Cofins AS ValorCofins," + Chr(13)
                SQL = SQL + " NVL(L.CodBaseCred,'03') AS CodBaseCred," + Chr(13)
                SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.DataPedido) AS NatRec" + Chr(13)
                SQL = SQL + " FROM VendaPedido v," + Chr(13)
                SQL = SQL + " VendaPedidoServ I," + Chr(13)
                SQL = SQL + " VendaPedidoItem PI," + Chr(13)
                SQL = SQL + " CadProduto P," + Chr(13)
                SQL = SQL + " LivCfop L" + Chr(13)
                SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   v.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                SQL = SQL + " AND   V.Registro = PI.Registro" + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Produto = PI.Produto" + Chr(13)
                SQL = SQL + " AND   V.Cfop = L.Codigo" + Chr(13)
                SQL = SQL + " AND   V.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
                SQL = SQL + " ORDER BY V.DataPedido,V.Registro,I.Produto"
                Set TblCons170 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons170.EOF) Then
                    TblCons170.MoveFirst
                    While Not (TblCons170.EOF)
                    If Apuracao = False Then
                        '************************************************************************************************************
                        If AcSeq <> TblCons170("Registro") Then
                            AcSeq = TblCons170("Registro")
                            Sequencia = 0
                        End If
                        Sequencia = Sequencia + 1
                        '************************************************************************************************************
                        Print #1, "|";
                        Print #1, "A170"; "|";                                                                                               '01-TIPO
                        Print #1, Trim(PFormat(Sequencia, "9999")); "|";                                                                     '02-SEQUENCIA
                        Print #1, Trim(TblCons170("Referencia")); "|";                                                                       '03-PRODUTO
                        Print #1, Trim(TblCons170("ProdutoNome")); "|";                                                                      '04-PRODUTONOME
                        Print #1, Trim(PFormat(TblCons170("Total"), "9999999999#,##")); "|";                                                 '05-VALORTOTAL
                        Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";                                              '06-DESCONTO
                        Print #1, "|";                                                                                                       '07-PRODUTOSITUACAO
                        Print #1, "|";                                                                                                       '08-OPERACAO MERCADO INTERNO
                        Print #1, MNull(Trim(TblCons170("CstPis"))); "|";                                                                    '09-SITUACAOPIS
                        Print #1, Trim(PFormat(TblCons170("PisBase"), "9999999999#,##")); "|";                                               '10-BASEPIS
                        Print #1, Trim(PFormat(MVal(TblCons170("CreditoPisPer")), "9999999999#,##")); "|";                                   '11-ALIQUOTAPIS
                        Print #1, Trim(PFormat(TblCons170("ValorPis"), "9999999999#,##")); "|";                                              '12-VALORPIS
                        Print #1, MNull(Trim(TblCons170("CstCofins"))); "|";                                                                 '13-SITUACAOCOFINS
                        Print #1, Trim(PFormat(TblCons170("CofinsBase"), "9999999999#,##")); "|";                                            '14-BASECOFINS
                        Print #1, Trim(PFormat(MVal(TblCons170("CreditoCofinsPer")), "9999999999#,##")); "|";                                '15-ALIQUOTACOFINS
                        Print #1, Trim(PFormat(TblCons170("ValorCofins"), "9999999999#,##")); "|";                                           '16-VALORCOFINS
                        Print #1, TblCons170("ContaContabil"); "|";                                                                          '17-ContaContabil
                        Print #1, "|"                                                                                                        '18-CENTRODECUSTO
                        '************************************************************************************************************
                        RA = RA + 1
                        RA170 = RA170 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        '************************************************************************************************************
                    End If
                    If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblCons100("Data")
                        ApCfop = TblCons170("Cfop")
                        ApCstPis = TblCons170("CstPis")
                        If ApCstPis = "" Then
                           MsgBox "Nota " + TblCons170("Nota") + ", está com CstPis nulo no produto " + TblCons170("Produto"), vbExclamation, "Atenção !!!"
                        End If
                        ApAliqPis = MVal(TblCons170("CreditoPisPer"))
                        ApBasePis = TblCons170("PisBase")
                        ApPis = MVal(TblCons170("ValorPis"))
                        ApCstCofins = TblCons170("CstCofins")
                        If ApCstCofins = "" Then
                           MsgBox "Nota " + TblCons170("Nota") + ", está com CstCofins nulo no produto " + TblCons170("Produto"), vbExclamation, "Atenção !!!"
                           ApCstCofins = MVal(TblCons170("CstCofins"))
                        End If
                        ApAliqCofins = MVal(TblCons170("CreditoCofinsPer"))
                        ApBaseCofins = MVal(TblCons170("CofinsBase"))
                        ApCofins = MVal(TblCons170("ValorCofins"))
                        ApBaseCred = MNull(TblCons170("CodBaseCred"))
                        ApRegFiscal = TblCons100("RegFiscal")
                        ApNatRec = MNull(TblCons170("NatRec"))
                        If ApNatRec = "" Then
                           MsgBox "NatRec Nula Produto : " + TblCons170("Produto") + " Pedido : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                        End If
                        ApOrigem = "A170"
                        ApValorTrib = TblCons170("PisBase")
                        ApValorNaoTrib = TblCons170("Total") - TblCons170("PisBase")
                        If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                           ApCodCont = "01"
                        Else
                           ApCodCont = "51"
                        End If
                        ApTotal = TblCons170("Total")
                        ApSistema = TblCons100("Registro")
                        ApProduto = TblCons170("Referencia")
                        If Not (ApCstPis = "" Or ApCstCofins = "") Then
                            '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                            Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, AcCfop)
                            '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        End If
                    End If
                    '************************************************************************************************************
                    TblCons170.MoveNext
                    '************************************************************************************************************
                Wend
                Set TblCons170 = Nothing
            End If
            '********************************************************************************************************************
            TblCons100.MoveNext
            '********************************************************************************************************************
            If Apuracao = False Then
                RA = RA + 1
                RA100 = RA100 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblCons100 = Nothing
End Sub
Private Sub Registro_A990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO A990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "A990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RA); "|"                                                                                                      '02-QUANTIDADE BLOCO C
    '****************************************************************************************************************************
    RA990 = RA990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_C001()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO C001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C001 "
    LblMns.Caption = "REGISTRO C001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C001"; "|";                                                                                                       '01-TIPO
    Print #1, "0"; "|"                                                                                                           '02-DADOS INFORMATDOS 0 SIM/1 NÃO
    '****************************************************************************************************************************
    RC = RC + 1
    RC001 = RC001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_C010()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO C010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C010 "
    LblMns.Caption = "REGISTRO C010": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C010"; "|";                                                                                                       '01-TIPO
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '02-CNPJCPF
    Print #1, "2"; "|"                                                                                                           '03-ANALITICO
    '****************************************************************************************************************************
    RC = RC + 1
    RC010 = RC010 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_C100()
    '*****************************************************************************************************************************
    Dim ProcDescIcms                                                                As Boolean
    '*****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(TxtDataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        ProcDescIcms = True
    Else
        ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
        If ChkGera(0).Value = 1 Then
            '*********************************************************************************************************************
            '************************************* REGISTRO C100 *****************************************************************
            '*********************************************************************************************************************
            SQL = ""
            SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " G.Registro," + Chr(13)
            SQL = SQL + " G.DocumentoEmitente," + Chr(13)
            SQL = SQL + " G.DocumentoEspecie," + Chr(13)
            SQL = SQL + " G.DocumentoSerie," + Chr(13)
            SQL = SQL + " G.Documento," + Chr(13)
            SQL = SQL + " F.CnpjCpf," + Chr(13)
            SQL = SQL + " E.Cnpj," + Chr(13)
            SQL = SQL + " G.ChaveNFe," + Chr(13)
            SQL = SQL + " G.IndPgto," + Chr(13)
            SQL = SQL + " G.DocumentoData," + Chr(13)
            SQL = SQL + " G.Data," + Chr(13)
            SQL = SQL + " G.RegFiscal," + Chr(13)
            SQL = SQL + " G.ValorContabil," + Chr(13)
            SQL = SQL + " G.Cfop," + Chr(13)
            SQL = SQL + " NVL(G.Desconto,0) AS Desconto," + Chr(13)
            SQL = SQL + " NVL(G.descontoitem,'0') AS DescontoItem," + Chr(13)
            SQL = SQL + " G.ValorTotal," + Chr(13)
            SQL = SQL + " G.SegFrete," + Chr(13)
            SQL = SQL + " G.DespAces," + Chr(13)
            SQL = SQL + " G.BaseIcms," + Chr(13)
            SQL = SQL + " G.Icms," + Chr(13)
            SQL = SQL + " G.IcmsSt," + Chr(13)
            SQL = SQL + " G.Ipi," + Chr(13)
            SQL = SQL + " G.Importacao," + Chr(13)
            SQL = SQL + " G.ImportacaoNumero," + Chr(13)
            '*********************************************************************************************************************
            '************************************* CFOP 556 ENVIAR PARA EMPRESAS MARCADAS ****************************************
            '*********************************************************************************************************************
            'Processo#00256730
            If Cfop556 = True Then
                    SQL = SQL + " NVL(G.ValorPis,0) AS ValorPis," + Chr(13)
                    SQL = SQL + " NVL(G.ValorCofins,0) AS ValorCofins," + Chr(13)
            Else
                    SQL = SQL + " (SELECT NVL(SUM(I.Pis),0) FROM EstGemsItem I WHERE SUBSTR(I.Cfop,2,3) <> '556' AND G.Registro = I.Registro) AS ValorPis," + Chr(13)
                    SQL = SQL + " (SELECT NVL(SUM(I.Cofins),0) FROM EstGemsItem I WHERE SUBSTR(I.Cfop,2,3) <> '556' AND G.Registro = I.Registro) AS ValorCofins," + Chr(13)
            End If
            '*********************************************************************************************************************
            SQL = SQL + " G.SituacaoDocFiscal AS SituacaoDocFiscal," + Chr(13)
            SQL = SQL + " G.ProprioTerceiros AS ProprioTerceiros" + Chr(13)
            SQL = SQL + " FROM EstGems G, CadTipoMovimento T, CadFornecedor F, CadEmpresa E, CobDocTipo C" + Chr(13)
            SQL = SQL + " WHERE G.Registro IN (SELECT    Registro FROM EstGemsItem)" + Chr(13)
            SQL = SQL + " AND   G.Registro IN (SELECT    Registro FROM EstGemsFiscais)" + Chr(13)
            SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
                SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEspecie <> 'CT'" + Chr(13)
            If CDate(TxtDataInicio) >= "01/01/2020" Then
                SQL = SQL + " AND   SUBSTR(G.Cfop,2,3) NOT IN ('253', '602', '605', '653')" + Chr(13)
                SQL = SQL + " AND   C.ModeloFiscal NOT IN ('06', '28', '29', '66')" + Chr(13)
            Else
                SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
                SQL = SQL + " AND   SUBSTR(G.Cfop,2,3) NOT IN ('602', '605')" + Chr(13)
            End If
            '*********************************************************************************************************************
            SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
            SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
            SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
            SQL = SQL + " AND   F.Codigo = G.DocumentoEmitente" + Chr(13)
            SQL = SQL + " AND   E.Codigo = G.Empresa" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
            SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
            '*********************************************************************************************************************
            If Desenvolvimento = True And Master = True Then
                'SQL = SQL + " AND   G.Registro = '0300000001176758'" + Chr(13)     '    QUICKACESS - Desenvolvimento - Sempre
            End If
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            '************************************* UNION PARA TRAZER NOTAS CANCELADAS E DENEGADAS ********************************
            '*********************************************************************************************************************
            SQL = SQL + " UNION " + Chr(13)
            '*********************************************************************************************************************
            SQL = SQL + " SELECT   " + Chr(13)
            SQL = SQL + " G.Registro," + Chr(13)
            SQL = SQL + " G.DocumentoEmitente," + Chr(13)
            SQL = SQL + " G.DocumentoEspecie," + Chr(13)
            SQL = SQL + " G.DocumentoSerie," + Chr(13)
            SQL = SQL + " G.Documento," + Chr(13)
            SQL = SQL + " F.CnpjCpf," + Chr(13)
            SQL = SQL + " E.Cnpj," + Chr(13)
            SQL = SQL + " G.ChaveNFe," + Chr(13)
            SQL = SQL + " G.IndPgto," + Chr(13)
            SQL = SQL + " G.DocumentoData," + Chr(13)
            SQL = SQL + " G.Data," + Chr(13)
            SQL = SQL + " G.RegFiscal," + Chr(13)
            SQL = SQL + " 0 AS ValorContabil," + Chr(13)
            SQL = SQL + " G.Cfop," + Chr(13)
            SQL = SQL + " NVL(G.Desconto,0) AS Desconto," + Chr(13)
            SQL = SQL + " NVL(G.descontoitem,'0') AS DescontoItem," + Chr(13)
            SQL = SQL + " 0 AS ValorTotal," + Chr(13)
            SQL = SQL + " 0 AS SegFrete," + Chr(13)
            SQL = SQL + " 0 AS DespAces," + Chr(13)
            SQL = SQL + " 0 AS BaseIcms," + Chr(13)
            SQL = SQL + " 0 AS Icms," + Chr(13)
            SQL = SQL + " 0 AS IcmsSt," + Chr(13)
            SQL = SQL + " 0 AS Ipi," + Chr(13)
            SQL = SQL + " G.Importacao," + Chr(13)
            SQL = SQL + " G.ImportacaoNumero," + Chr(13)
            SQL = SQL + " 0 AS ValorPis," + Chr(13)
            SQL = SQL + " 0 AS ValorCofins," + Chr(13)
            SQL = SQL + " G.SituacaoDocFiscal AS SituacaoDocFiscal," + Chr(13)
            SQL = SQL + " G.ProprioTerceiros AS ProprioTerceiros" + Chr(13)
            SQL = SQL + " FROM EstGems G, CadTipoMovimento T, CadFornecedor F, CadEmpresa E" + Chr(13)
            SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento IN(SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
                SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEspecie <> 'CT'" + Chr(13)
            SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
            SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
            SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
            SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
            SQL = SQL + " AND   F.Codigo = G.DocumentoEmitente" + Chr(13)
            SQL = SQL + " AND   E.Codigo = G.Empresa" + Chr(13)
            SQL = SQL + " AND   G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
            SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   G.SituacaoDocFiscal IN ('02', '04')" + Chr(13)
            SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
            SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
            SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
            SQL = SQL + " ORDER BY V.DocumentoData,V.Registro"
            '*********************************************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            DoEvents
            '*********************************************************************************************************************
            Set TblCons100 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons100.EOF) Then
                TblCons100.MoveFirst
                While Not (TblCons100.EOF)
                    '*************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO C100 "
                    LblMns.Caption = "REGISTRO C100-Gems": DoEvents
                    '*************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1
                    DoEvents
                    '*************************************************************************************************************
                    PisImposto = MVal(TblCons100("ValorPis"))
                    CofinsImposto = MVal(TblCons100("ValorCofins"))
                    '*************************************************************************************************************
                    SQL = " SELECT    SUM(I.Total * P.CreditoPisPer / 100) AS PisST" + Chr(13)
                    SQL = SQL + " FROM EstGemsItem I,CadProduto P" + Chr(13)
                    SQL = SQL + " WHERE I.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                    SQL = SQL + " AND   P.CreditoPis = '3'"
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    PisST = MVal(TblCons("PisST"))
                    Set TblCons = Nothing
                    '*************************************************************************************************************
                    SQL = " SELECT    SUM(I.Total * P.CreditoCofinsPer / 100) AS CofinsST" + Chr(13)
                    SQL = SQL + " FROM EstGemsItem I,CadProduto P" + Chr(13)
                    SQL = SQL + " WHERE I.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                    SQL = SQL + " AND   P.CreditoCofins = '3'"
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    CofinsST = MVal(TblCons("CofinsST"))
                    Set TblCons = Nothing
                    '*************************************************************************************************************
                    ModeloFiscal = Vinculo_ModeloFiscal(TblCons100("DocumentoEspecie"))
                    '*************************************************************************************************************
                    If Apuracao = False Then
                        If Not (PFormat(TblCons100("SituacaoDocFiscal"), "##") = "02" Or PFormat(TblCons100("SituacaoDocFiscal"), "##") = "04") Then
                            Print #1, "|";
                            Print #1, "C100"; "|";                                                                                                    '01-Tipo
                            Print #1, "0"; "|";                                                                                                       '02-Entrada 1 Saida
                            CnpjEmpresa = TblCons100("Cnpj")
                            CNPJDest = TblCons100("CnpjCpf")
                            If TblCons100("ProprioTerceiros") = "P" Or (MNull(TblCons100("ImportacaoNumero")) <> "" And (TblCons100("Importacao") = "0" Or TblCons100("Importacao") = "1")) Then
                                Print #1, "0"; "|";                                                                                                   '03-0 Propria
                            Else
                                Print #1, "1"; "|";                                                                                                   '03-1 Terceiros
                            End If
                            Print #1, Trim(TblCons100("Referencia")); "|";
                            Print #1, ModeloFiscal; "|";                                                                                              '05-Modelo Nf
                            Print #1, PFormat(TblCons100("SituacaoDocFiscal"), "##"); "|";                                                            '06-00 Normal 02 Cancelado
                            Print #1, MNull(TblCons100("DocumentoSerie")); "|";                                                                       '07-Serie
                            Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                             '08-Numero Nf
                            Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                       '09-ChaveNfe
                            Print #1, Format(TblCons100("DocumentoData"), "DDMMYYYY"); "|";                                                           '10-DocumentoData
                            Print #1, Format(TblCons100("Data"), "DDMMYYYY"); "|";                                                                    '11-DataEntrada
                            Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                              '12-Total Nota
                            Print #1, Trim(PFormat(TblCons100("IndPgto"), "#")); "|";                                                                 '13-9/Sem Pagamento 0/A Vista 1/A Prazo
                            Print #1, Trim(PFormat((TblCons100("Desconto")), "9999999999#,##")); "|";                                                 '14-Desconto
                            Print #1, "0,00"; "|";                                                                                                    '15-Desconto Zfmanaus
                            Print #1, Trim(PFormat(MVal(TblCons100("ValorContabil")) + MVal(TblCons100("Desconto")) - MVal(TblCons100("DespAces")) - MVal(TblCons100("SegFrete")), "9999999999#,##")); "|"; '16-Valortotalmercadoria
                            If TblCons100("SegFrete") <> 0 Then
                                Print #1, "2"; "|";                                                                                                   '17-Frete Destinatario
                            Else
                                Print #1, "9"; "|";                                                                                                   '17-Frete Emitente
                            End If
                            Print #1, Trim(PFormat(TblCons100("SegFrete"), "9999999999#,##")); "|";                                                   '18-ValorFrete
                            Print #1, "0,00"; "|";                                                                                                    '19-ValorSeguro
                            Print #1, Trim(PFormat(TblCons100("DespAces"), "9999999999#,##")); "|";                                                   '20-ValorDespesa
                            Print #1, Trim(PFormat(TblCons100("BaseIcms"), "9999999999#,##")); "|";                                                   '21-ValorBaseIcms
                            Print #1, Trim(PFormat(TblCons100("Icms"), "9999999999#,##")); "|";                                                       '22-Icms
                            '*****************************************************************************************************
                            BaseIcmsSt = MVal(0)
                            Set TblCons = Nothing
                            Print #1, Trim(PFormat(BaseIcmsSt, "9999999999#,##")); "|";                                                               '23-BaseIcmsSt St
                            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                        '24-Icms St
                            If TipoOracle = "VAREJO" Then
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '25-Ipi
                            Else
                                Print #1, Trim(PFormat(TblCons100("Ipi"), "9999999999#,##")); "|";
                            End If
                            Print #1, Trim(PFormat(PisImposto, "9999999999#,##")); "|";                                                               '26-Pis
                            Print #1, Trim(PFormat(CofinsImposto, "9999999999#,##")); "|";                                                            '27-Cofins
                            Print #1, Trim(PFormat(PisST, "9999999999#,##")); "|";                                                                    '28-Pis St
                            Print #1, Trim(PFormat(CofinsST, "9999999999#,##")); "|"                                                                  '29-Cofins St
                        Else
                           'SITUAÇÃO PARA NOTAS DE FATURAMENTO COM EFEITO DE ENTRADA QUE FORAM CANCELADAS OU DENEGADAS
                            Print #1, "|";
                            Print #1, "C100"; "|";                                                                                                    '01-Tipo
                            Print #1, "0"; "|";                                                                                                       '02-Entrada 1 Saida
                            CnpjEmpresa = TblCons100("Cnpj")
                            CNPJDest = TblCons100("CnpjCpf")
                            If TblCons100("ProprioTerceiros") = "P" Then
                                Print #1, "0"; "|";                                                                                                   '03-0 Propria
                            Else
                                Print #1, "1"; "|";                                                                                                   '03-1 Terceiros
                            End If
                            Print #1, "|";                                                                                                            '04-Cod_Part
                            Print #1, ModeloFiscal; "|";                                                                                              '05-Cod Modelo
                            If PFormat(TblCons100("SituacaoDocFiscal"), "##") = "02" Then
                                Print #1, "02"; "|";                                                                                                  '06-02 Cancelado
                            Else
                                Print #1, "04"; "|";                                                                                                  '06-04 deNegado
                            End If
                            Print #1, MNull(TblCons100("DocumentoSerie")); "|";                                                                       '07-Serie
                            Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                             '08-Numero Nf
                            Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                       '09-ChaveNfe
                            Print #1, "|";                                                                                                            '10-DocumentoData
                            Print #1, "|";                                                                                                            '11-DataEntrada
                            Print #1, "|";                                                                                                            '12-Total Nota
                            Print #1, "|";                                                                                                            '13-9/Sem Pagamento 0/A Vista 1/A Prazo
                            Print #1, "|";                                                                                                            '14-Desconto
                            Print #1, "|";                                                                                                            '15-Desconto Zfmanaus
                            Print #1, "|";                                                                                                            '16-ValorTotalMercadoria
                            Print #1, "|";                                                                                                            '17-Frete Destinatario
                            Print #1, "|";                                                                                                            '18-ValorFrete
                            Print #1, "|";                                                                                                            '19-ValorSeguro
                            Print #1, "|";                                                                                                            '20-ValorDespesa
                            Print #1, "|";                                                                                                            '21-ValorBaseIcms
                            Print #1, "|";                                                                                                            '22-Icms
                            Print #1, "|";                                                                                                            '23-BaseIcmsSt St
                            Print #1, "|";                                                                                                            '24-Icms St
                            Print #1, "|";                                                                                                            '25-Ipi
                            Print #1, "|";                                                                                                            '26-Pis
                            Print #1, "|";                                                                                                            '27-Cofins
                            Print #1, "|";                                                                                                            '28-Pis St
                            Print #1, "|"                                                                                                             '29-Cofins St
                        End If
                    End If
                    '*************************************************************************************************************
                    '***************************** REGISTRO C120 *****************************************************************
                    '*************************************************************************************************************
                    SQL = " SELECT      " + Chr(13)
                    SQL = SQL + " Registro," + Chr(13)
                    SQL = SQL + " Importacao," + Chr(13)
                    SQL = SQL + " ImportacaoNumero," + Chr(13)
                    SQL = SQL + " Cfop," + Chr(13)
                    SQL = SQL + " '53' AS SituacaoPis," + Chr(13)
                    SQL = SQL + " '53' AS SituacaoCofins," + Chr(13)
                    SQL = SQL + " 1.65 AS CreditoPisPer," + Chr(13)
                    SQL = SQL + " 7.60 AS CreditoCofinsPer," + Chr(13)
                    SQL = SQL + " '01' AS CodBaseCred," + Chr(13)
                    SQL = SQL + " RegFiscal AS RegFiscal," + Chr(13)
                    SQL = SQL + " '999' AS NatRec," + Chr(13)
                    SQL = SQL + " NVL(BasePis,0) AS PisBase," + Chr(13)
                    SQL = SQL + " NVL(BaseCofins,0) AS CofinsBase," + Chr(13)
                    SQL = SQL + " NVL(ValorPis,0) AS ValorPis," + Chr(13)
                    SQL = SQL + " NVL(ValorCofins,0) AS ValorCofins" + Chr(13)
                    SQL = SQL + " FROM EstGems" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                        SQL = SQL + " AND   IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   TipoGems IN ('1','2') AND Cfop <> '9999'" + Chr(13)
                    SQL = SQL + " AND   SUBSTR(Cfop,1,1) = " + MSqlStr("3") + Chr(13)
                    SQL = SQL + " AND   Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                    SQL = SQL + " ORDER BY Documentodata,Registro"
                    '*************************************************************************************************************
                    Set TblCons120 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons120.EOF) Then
                        '*********************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C120 "
                        LblMns.Caption = "REGISTRO C120-Importação": DoEvents
                        '*********************************************************************************************************
                        If Apuracao = False Then
                            '*****************************************************************************************************
                            Print #1, "|";
                            Print #1, "C120"; "|";                                                                                                    '01-Tipo
                            Print #1, Trim(TblCons120("Importacao")); "|";                                                                            '02-0 deClaRacaO 1 SImpLIFICada
                            Print #1, Trim(TblCons120("ImportacaoNumero")); "|";                                                                      '03-ImporTAcaoNumero
                            '*****************************************************************************************************
                            PisImposto = MVal(TblCons120("ValorPis"))
                            CofinsImposto = MVal(TblCons120("ValorCofins"))
                            Print #1, Trim(PFormat(PisImposto, "9999999999#,##")); "|";                                                               '04-Pis
                            Print #1, Trim(PFormat(CofinsImposto, "9999999999#,##")); "|";                                                            '05-Cofins
                            Print #1, "|"                                                                                                             '06-DrawbACK
                            '*****************************************************************************************************
                            RC = RC + 1
                            RC120 = RC120 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                        End If
                        If Apuracao = True Then
                            ApEmpresa = EmpresaBase
                            ApData = TblCons100("Data")
                            ApCfop = TblCons120("Cfop")
                            ApCstPis = TblCons120("SituacaoCofins")
                            ApAliqPis = MVal(TblCons120("CreditoPisPer"))
                            ApBasePis = TblCons120("PisBase")
                            ApPis = TblCons120("ValorPis")
                            ApCstCofins = TblCons120("SituacaoCofins")
                            ApAliqCofins = MVal(TblCons120("CreditoCofinsPer"))
                            ApBaseCofins = TblCons120("CofinsBase")
                            ApCofins = TblCons120("ValorCofins")
                            ApBaseCred = MNull(TblCons120("CodBaseCred"))
                            ApRegFiscal = TblCons120("RegFiscal")
                            ApNatRec = MNull(TblCons120("NatRec"))
                            ApOrigem = "C120"
                            ApValorTrib = TblCons120("PisBase")
                            ApValorNaoTrib = 0
                            ApCodCont = ""
                            ApTotal = TblCons120("PisBase")
                            ApSistema = TblCons100("Registro")
                            ApProduto = "000000"
                            '*****************************************************************************************************
                            Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                            '*****************************************************************************************************
                        End If
                    End If
                    '*************************************************************************************************************
                    Set TblCons120 = Nothing
                    '*************************************************************************************************************
                    '***************************** REGISTRO C170 *****************************************************************
                    '*************************************************************************************************************
                    SQL = " SELECT      " + Chr(13)
                    SQL = SQL + " G.Registro AS Registro," + Chr(13)
                    SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                    SQL = SQL + " G.TipoMovimento AS TipoMovimento," + Chr(13)
                    SQL = SQL + " G.Documento AS Nota," + Chr(13)
                    SQL = SQL + " I.Produto AS Produto," + Chr(13)
                    SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                    SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
                    SQL = SQL + " I.Quantidade * I.Embalagem AS Quantidade," + Chr(13)
                    SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
                    SQL = SQL + " (I.Total) AS Total," + Chr(13)
                    SQL = SQL + " I.Quantidade * I.Custo AS Custo," + Chr(13)
                    SQL = SQL + " (I.Total) AS ValorMerc," + Chr(13)
                    SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
                    SQL = SQL + " I.DespAces AS DespAces," + Chr(13)
                    SQL = SQL + " I.DespAcesNT AS DespAcesNT," + Chr(13)
                    SQL = SQL + " I.SegFrete AS SegFrete," + Chr(13)
                    SQL = SQL + " I.Cst AS Situacao," + Chr(13)
                    SQL = SQL + " I.CstIpi AS SituacaoIpi," + Chr(13)
                    If Cfop556 = True Then
                        SQL = SQL + " I.CstPis AS SituacaoPis," + Chr(13)
                        SQL = SQL + " I.CstCofins AS SituacaoCofins," + Chr(13)
                    Else
                        SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556','99',I.CstPis) AS SituacaoPis," + Chr(13)
                        SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556','99',I.CstCofins) AS SituacaoCofins," + Chr(13)
                    End If
                    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
                    SQL = SQL + " I.Icms AS Icms," + Chr(13)
                    SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
                    SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
                    SQL = SQL + " I.BaseIcmsSt AS BaseIcmsSt," + Chr(13)
                    SQL = SQL + " 0 AS AliquotaSt," + Chr(13)
                    SQL = SQL + " I.ValorIcmsSt AS ValorIcmsSt," + Chr(13)
                    SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
                    SQL = SQL + " I.Ipi AS Ipi," + Chr(13)
                    '*********************************************************************************************************************
                    '************************************* CFOP 556 ENVIAR PARA EMPRESAS MARCADAS ****************************************
                    '*********************************************************************************************************************
                    'Processo#00256730
                    If Cfop556 = True Then
                            SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                            SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
                            SQL = SQL + " I.AliquotaPis AS CreditoPisPer," + Chr(13)
                            SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
                            SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                            SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
                            SQL = SQL + " I.AliquotaCofins AS CreditoCofinsPer," + Chr(13)
                            SQL = SQL + " I.Cofins AS ValorCofins," + Chr(13)
                    Else
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.PisBase) AS PisBase," + Chr(13)
                            SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.AliquotaPis) AS CreditoPisPer," + Chr(13)
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.Pis) AS ValorPis," + Chr(13)
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.CofinsBase) AS CofinsBase," + Chr(13)
                            SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.AliquotaCofins) AS CreditoCofinsPer," + Chr(13)
                            SQL = SQL + " DECODE(SUBSTR(I.Cfop,2,3),'556',0,I.Cofins) AS ValorCofins," + Chr(13)
                    End If
                    '*********************************************************************************************************************
                    SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
                    SQL = SQL + " P.NatRec AS NatRec" + Chr(13)
                    SQL = SQL + " FROM EstGems G," + Chr(13)
                    SQL = SQL + " EstGemsItem I," + Chr(13)
                    SQL = SQL + " CadTipoMovimento T," + Chr(13)
                    SQL = SQL + " CadProduto P," + Chr(13)
                    SQL = SQL + " LivCfop L" + Chr(13)
                    SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                        SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
                    SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
                    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   I.Quantidade * I.Embalagem > 0" + Chr(13)
                    SQL = SQL + " AND   I.Total > 0" + Chr(13)
                    SQL = SQL + " AND   G.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                    SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
                    SQL = SQL + " ORDER BY G.DocumentoData,G.Registro,I.Sequencia" + Chr(13)
                    '*************************************************************************************************************
                    Set TblCons170 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons170.EOF) Then
                        '*********************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C170 "
                        LblMns.Caption = "REGISTRO C170-Gems Produtos": DoEvents
                        '*********************************************************************************************************
                        TblCons170.MoveFirst
                        Sequencia = 0
                        While Not (TblCons170.EOF)
                            Quantidade# = TblCons170("Quantidade")
                            BaseIpi# = TblCons170("BaseIpi")
                            ValorIpi# = TblCons170("Ipi")
                            If BaseIpi# > 0 Then
                                If TblCons170("Ipi") > 0 Then
                                    If TblCons170("BaseIpi") <> 0 Then
                                        AliquotaIpi# = Round((TblCons170("Ipi") / TblCons170("BaseIpi") * 100), 2)
                                    Else
                                        AliquotaIpi# = 0
                                    End If
                                Else
                                    AliquotaIpi# = 0
                                End If
                            Else
                                BaseIpi# = 0
                                AliquotaIpi# = 0
                                ValorIpi# = 0
                            End If
                            PisValor# = MVal(TblCons170("ValorPis"))
                            PisValorReal# = PisValor# / Quantidade#
                            CofinsValor# = MVal(TblCons170("ValorCofins"))
                            CofinsValorReal# = CofinsValor# / Quantidade#
                            '*****************************************************************************************************
                            If Apuracao = False Then
                                Sequencia = Sequencia + 1
                                '*************************************************************************************************
                                If TblCons170("PisBase") <> TblCons170("Total") And TblCons170("PisBase") <> 0 And (TblCons170("SituacaoPis") = "50" Or TblCons170("SituacaoPis") = "53") Then
                                   ValorIcms = TblCons170("ValorIcms")
                                Else
                                   ValorIcms = 0
                                End If
                                '*************************************************************************************************
                                Print #1, "|";
                                Print #1, "C170"; "|";                                                                                                '01-Tipo
                                Print #1, Trim(PFormat(Sequencia, "999999")); "|";                                                                    '02-Sequencia
                                Print #1, Trim(TblCons170("Referencia")); "|";                                                                        '03-Produto
                                Print #1, Trim(TblCons170("ProdutoNome")); "|";                                                                       '04-ProdutoNome
                                Print #1, Trim(PFormat(Quantidade#, "9999999999#,#####")); "|";                                                       '05-Quantidade
                                Print #1, Trim(TblCons170("ProdutoUn")); "|";                                                                         '06-ProdutoUn
                                Print #1, Trim(PFormat(MVal(TblCons170("ValorMerc")) + MVal(TblCons170("Desconto")) - MVal(TblCons170("DespAces")) - MVal(TblCons170("DespAcesNT")) - MVal(TblCons170("SegFrete")), "9999999999#,##")); "|"; '07-Valortotal
                               'Print #1, Trim(PFormat(TblCons170("Desconto") + ValorIcms, "9999999999#,##")); "|";                                   '08-Desconto
                                Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";                                               '08-Desconto
                                Print #1, "0"; "|";                                                                                                   '09-MovEstoque 0 Sim 1 Não
                                Print #1, MNull(Trim(TblCons170("Situacao"))); "|";                                                                   '10-ProdutoSituacao
                                Print #1, Trim(TblCons170("Cfop")); "|";                                                                              '11-Cfop
                                Print #1, Trim(TblCons170("TipoMovimento")); "|";                                                                     '12-Cod.Nat.Operação
                                Print #1, Trim(PFormat(TblCons170("BaseIcms"), "9999999999#,##")); "|";                                               '13-BaseIcms
                                Print #1, Trim(PFormat(TblCons170("Icms"), "9999999999#,##")); "|";                                                   '14-AliquotaIcms
                                Print #1, Trim(PFormat(TblCons170("ValorIcms"), "9999999999#,##")); "|";                                              '15-VrIcms
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '16-BaseIcmsSt
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '17-AliquotasT
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '18-ValorIcmsSt
                                If TipoOracle = "INDUSTRIA" Then
                                    Print #1, "0"; "|";                                                                                               '19-Recolhimento Ipi : 0 Mensal 1 deCENDIaL
                                    Print #1, MNull(Trim(TblCons170("SituacaoIpi"))); "|";                                                            '20-Cod.St Ipi
                                    Print #1, "|";                                                                                                    '21-Cod.Enquadramento
                                Else
                                    Print #1, "0"; "|";
                                    Print #1, MNull(Trim(TblCons170("SituacaoIpi"))); "|";
                                    Print #1, "|";
                                End If
                                If TipoOracle = "VAREJO" Then
                                    Print #1, Trim(PFormat(0, "9999999999#,##")); "|";
                                    Print #1, Trim(PFormat(0, "9999999999#,##")); "|";
                                    Print #1, Trim(PFormat(0, "9999999999#,##")); "|";
                                Else
                                    Print #1, Trim(PFormat(TblCons170("BaseIpi"), "9999999999#,##")); "|";                                            '22-BaseIpi
                                    Print #1, Trim(PFormat(AliquotaIpi#, "9999999999#,##")); "|";                                                     '23-AliquotaIpi
                                    Print #1, Trim(PFormat(ValorIpi#, "9999999999#,##")); "|";                                                        '24-ValorIpi
                                End If
                                Print #1, TblCons170("SituacaoPis"); "|";                                                                             '25-Cod.St Pis
                                Print #1, Trim(PFormat(TblCons170("PisBase"), "9999999999#,##")); "|";                                                '26-BasePis
                                Print #1, Trim(PFormat(MVal(TblCons170("CreditoPisPer")), "99999999#,####")); "|";                                    '27-AliquotaPis
                                Print #1, "|";                                                                                                        '28-QuantidadePis
                                Print #1, "|";                                                                                                        '29-PisValorReal
                                Print #1, Trim(PFormat(TblCons170("ValorPis"), "9999999999#,##")); "|";                                               '30-ValorPis
                                Print #1, TblCons170("SituacaoCofins"); "|";                                                                          '31-Cod.St Cofins
                                Print #1, Trim(PFormat(TblCons170("CofinsBase"), "9999999999#,##")); "|";                                             '32-BaseCofins
                                Print #1, Trim(PFormat(MVal(TblCons170("CreditoCofinsPer")), "99999999#,####")); "|";                                 '33-AliquotaCofins
                                Print #1, "|";                                                                                                        '34-QuantidadeCofins
                                Print #1, "|";                                                                                                        '35-CofinsValorReal
                                Print #1, Trim(PFormat(TblCons170("ValorCofins"), "9999999999#,##")); "|";                                            '36-ValorCofins
                                Print #1, TblCons170("ContaContabil"); "|"                                                                            '37-Cta.Contabil
                                '*************************************************************************************************
                                RC = RC + 1
                                RC170 = RC170 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                                '*************************************************************************************************
                            End If
                            If Apuracao = True Then
                                If MNull(TblCons100("ImportacaoNumero")) <> "" Then GoTo 190
                                ApEmpresa = EmpresaBase
                                ApData = TblCons100("Data")
                                ApCfop = MNull(TblCons170("Cfop"))
                                ApCstPis = MNull(TblCons170("SituacaoPis"))
                                If ApCstPis = "" Then
                                    MsgBox "Nota de entrada " + TblCons170("Nota") + ", está com CstPis/Cofins nulo no produto " + TblCons170("Produto"), vbExclamation, "Atenção !!!"
                                End If
                                ApAliqPis = MVal(TblCons170("CreditoPisPer"))
                                ApBasePis = TblCons170("PisBase")
                                If IsNull(ApBasePis) Then
                                    MsgBox "Nao Passou o Calculo Produto : " + TblCons170("Produto") + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                                    ApBasePis = MVal(TblCons170("PisBase"))
                                End If
                                ApPis = MVal(TblCons170("ValorPis"))
                                ApCstCofins = MNull(TblCons170("SituacaoCofins"))
                                ApAliqCofins = MVal(TblCons170("CreditoCofinsPer"))
                                ApBaseCofins = MVal(TblCons170("CofinsBase"))
                                ApCofins = MVal(TblCons170("ValorCofins"))
                                ApBaseCred = MNull(TblCons170("CodBaseCred"))
                                ApRegFiscal = TblCons100("RegFiscal")
                                ApNatRec = MNull(TblCons170("NatRec"))
                                If ApNatRec = "" Then
                                    MsgBox "NatRec Nula Produto : " + TblCons170("Produto") + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                                End If
                                If MNull(ApRegFiscal) = "" Then
                                    MsgBox "Registro Fiscal Nulo : " + " Gems : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                                End If
                                ApOrigem = "C170"
                                ApValorTrib = TblCons170("PisBase")
                                ApCodCont = ""
                                ApTotal = TblCons170("Total") '                                                                                       'Darlan 22/10/2015-Causa Nori
                                ApValorNaoTrib = PFormat(MVal(TblCons170("ValorMerc")) - MVal(TblCons170("PisBase")), "9999999999#,##")
                                ApSistema = TblCons100("Registro")
                                ApProduto = TblCons170("Referencia")
                                If Not (ApCstPis = "" Or ApCstCofins = "") Then
                                    '*********************************************************************************************
                                    Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                                    '*********************************************************************************************
                                End If
                            End If
                            '*****************************************************************************************************
                            TblCons170.MoveNext
                            '*****************************************************************************************************
                        Wend
                    End If
                    Set TblCons170 = Nothing
                    '*************************************************************************************************************
190
                    TblCons100.MoveNext
                    '*************************************************************************************************************
                    If Apuracao = False Then
                        RC = RC + 1
                        RC100 = RC100 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                Wend
            End If
            Set TblCons100 = Nothing
        End If
    End If
    If ChkGera(1).Value = 1 Then
        '*************************************************************************************************************************
        '***************************************** REGISTRO C100 *****************************************************************
        '*************************************************************************************************************************
        SQL = ""
        SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Destinatario AS DocumentoEmitente," + Chr(13)
        SQL = SQL + " DECODE (ChaveNFe,Null,'NF','FE') AS DocumentoEspecie," + Chr(13)
        SQL = SQL + " EntSai," + Chr(13)
        SQL = SQL + " CanceladoOk," + Chr(13)
        SQL = SQL + " Serie AS DocumentoSerie," + Chr(13)
        SQL = SQL + " Nota AS Documento," + Chr(13)
        SQL = SQL + " RegFiscal," + Chr(13)
        SQL = SQL + " ChaveNFe," + Chr(13)
        SQL = SQL + " IndPgto," + Chr(13)
        SQL = SQL + " DataPedido AS DocumentoData," + Chr(13)
        SQL = SQL + " DataMovimento AS Data," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " ValorGlobal," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " SituacaoDocFiscal," + Chr(13)
        SQL = SQL + " NVL(Desconto,0) AS Desconto," + Chr(13)
        SQL = SQL + " NVL(OutrosDescontos,0) AS OutrosDescontos," + Chr(13)
        SQL = SQL + " NVL(descontoitem,'0') AS DescontoItem," + Chr(13)
        SQL = SQL + " ValorTotal," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " DespAces," + Chr(13)
        SQL = SQL + " BaseIcms," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " NVL(ValorPis,0) AS ValorPis," + Chr(13)
        SQL = SQL + " NVL(ValorCofins,0) AS ValorCofins" + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   Registro IN(SELECT       Registro FROM VendaPedidoItem)" + Chr(13)
        SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        SQL = SQL + " AND   Cfop IN (SELECT       Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   SUBSTR(Cfop,2,3) NOT IN ('605', '602')" + Chr(13)
        SQL = SQL + " AND   EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   Canceladook IS NULL" + Chr(13)
        SQL = SQL + " AND   SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        '*************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        '*************************************************************************************************************************
        '***************************************** SELECT ABAIXO PARA TRAZER AS CANCELADAS E DENEGADAS ***************************
        '*************************************************************************************************************************
        SQL = SQL + " SELECT      " + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Destinatario AS DocumentoEmitente," + Chr(13)
        SQL = SQL + " DECODE (ChaveNFe,Null,'NF','FE') AS DocumentoEspecie," + Chr(13)
        SQL = SQL + " EntSai," + Chr(13)
        SQL = SQL + " CanceladoOk," + Chr(13)
        SQL = SQL + " Serie AS DocumentoSerie," + Chr(13)
        SQL = SQL + " Nota AS Documento," + Chr(13)
        SQL = SQL + " RegFiscal," + Chr(13)
        SQL = SQL + " ChaveNFe," + Chr(13)
        SQL = SQL + " IndPgto," + Chr(13)
        SQL = SQL + " DataPedido AS DocumentoData," + Chr(13)
        SQL = SQL + " DataMovimento AS Data," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " ValorGlobal," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " SituacaoDocFiscal," + Chr(13)
        SQL = SQL + " NVL(Desconto,0) AS Desconto," + Chr(13)
        SQL = SQL + " NVL(OutrosDescontos,0) AS OutrosDescontos," + Chr(13)
        SQL = SQL + " NVL(descontoitem,'0') AS DescontoItem," + Chr(13)
        SQL = SQL + " 0 AS ValorTotal," + Chr(13)
        SQL = SQL + " 0 AS SegFrete," + Chr(13)
        SQL = SQL + " 0 AS DespAces," + Chr(13)
        SQL = SQL + " 0 AS BaseIcms," + Chr(13)
        SQL = SQL + " 0 AS Icms," + Chr(13)
        SQL = SQL + " 0 AS IcmsSt," + Chr(13)
        SQL = SQL + " 0 AS Ipi," + Chr(13)
        SQL = SQL + " 0 AS ValorPis," + Chr(13)
        SQL = SQL + " 0 AS ValorCofins" + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        SQL = SQL + " AND   Cfop IN (SELECT       Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   SituacaoDocFiscal IN ('02', '04')" + Chr(13)
        '*************************************************************************************************************************
        SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
        SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
        SQL = SQL + " AND P.Tipo='DES'" + Chr(13)
        SQL = SQL + " ORDER BY V.Data,V.Registro"
        '*************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        DoEvents
        '*************************************************************************************************************************
        Set TblCons100 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons100.EOF) Then
            TblCons100.MoveFirst
            While Not (TblCons100.EOF)
                '*****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO C100 "
                LblMns.Caption = "REGISTRO C100-Pedidos": DoEvents
                '*****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                DoEvents
                '*****************************************************************************************************************
                PisImposto = MVal(TblCons100("ValorPis"))
                CofinsImposto = MVal(TblCons100("ValorCofins"))
                '*****************************************************************************************************************
                SQL = " SELECT       SUM(I.Total * P.CreditoPisPer / 100) AS PisST" + Chr(13)
                SQL = SQL + " FROM VendaPedidoItem I,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE I.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   P.CreditoPis = '3'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                PisST = MVal(TblCons("PisST"))
                Set TblCons = Nothing
                '*****************************************************************************************************************
                SQL = " SELECT       SUM(I.Total * P.CreditoCofinsPer / 100) AS CofinsST" + Chr(13)
                SQL = SQL + " FROM VendaPedidoItem I,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE I.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   P.CreditoCofins = '3'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CofinsST = MVal(TblCons("CofinsST"))
                Set TblCons = Nothing
                '*****************************************************************************************************************
                ModeloFiscal = Vinculo_ModeloFiscal(TblCons100("DocumentoEspecie"))
                '*****************************************************************************************************************
                If Apuracao = False Then
                    Print #1, "|";
                    Print #1, "C100"; "|";                                                                                                            '01-Tipo
                    If TblCons100("EntSai") = "E" Then
                        Print #1, "0"; "|";                                                                                                           '02-0 Entrada 1 Saida
                    Else
                        Print #1, "1"; "|";
                    End If
                    Print #1, "0"; "|";                                                                                                               '03-0 Propria 1 Terceiros
                    If MNull(TblCons100("SituacaoDocFiscal")) = "02" Or MNull(TblCons100("SituacaoDocFiscal")) = "04" Then
                        Print #1, "|";                                                                                                                '04-Codigo
                    Else
                        Print #1, Trim(TblCons100("Referencia")); "|";
                    End If
                    Print #1, ModeloFiscal; "|";                                                                                                      '05-Modelo Nf
                    If MNull(TblCons100("SituacaoDocFiscal")) = "02" Or MNull(TblCons100("SituacaoDocFiscal")) = "04" Then
                        If MNull(TblCons100("SituacaoDocFiscal")) = "02" Then
                            Print #1, "02"; "|";                                                                                                      '06-00-Normal/02-Cancelado/04-deNegado/06-Complementar
                        Else
                            Print #1, "04"; "|";                                                                                                      '06-00-Normal/02-Cancelado/04-deNegado/06-Complementar
                        End If
                        Print #1, TblCons100("DocumentoSerie"); "|";                                                                                  '07-Serie
                        Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                                 '08-Numero Nf
                        Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                           '09-ChaveNfe
                        Print #1, "|";                                                                                                                '10-DocumentoData
                        Print #1, "|";                                                                                                                '11-DataEntrada
                        Print #1, "|";                                                                                                                '12-Total Nota
                        Print #1, "|";                                                                                                                '13-A Prazo
                        Print #1, "|";                                                                                                                '14-Desconto
                        Print #1, "|";                                                                                                                '15-Desconto Zfmanaus
                        Print #1, "|";                                                                                                                '16-ValorTotal
                        Print #1, "|";                                                                                                                '17-Frete Destinatario
                        Print #1, "|";                                                                                                                '19-ValorFrete
                        Print #1, "|";                                                                                                                '20-ValorSeguro
                        Print #1, "|";                                                                                                                '21-ValorDespesa
                        Print #1, "|";                                                                                                                '22-ValorBaseIcms
                        Print #1, "|";                                                                                                                '23-Icms
                        Print #1, "|";                                                                                                                '24-BaseIcmsSt
                        Print #1, "|";                                                                                                                '25-Icms St
                        Print #1, "|";                                                                                                                '26-Ipi
                        Print #1, "|";                                                                                                                '27-Pis
                        Print #1, "|";                                                                                                                '28-Cofins
                        Print #1, "|";                                                                                                                '29-Pis St
                        Print #1, "|"                                                                                                                 '30-Cofins St
                    Else
                        If MVal(TblCons100("ValorContabil")) = 0 And MVal(TblCons100("Icms")) <> 0 Then
                            Print #1, "06"; "|";                                                                                                      '06-00-Normal/02-Cancelado/06-Complementar
                        Else
                            Print #1, "00"; "|";
                        End If
                        Print #1, TblCons100("DocumentoSerie"); "|";                                                                                  '07-Serie
                        Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                                 '08-Numero Nf
                        Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                           '09-ChaveNfe
                        Print #1, Format(TblCons100("DocumentoData"), "DDMMYYYY"); "|";                                                               '10-DocumentoData
                        Print #1, Format(TblCons100("Data"), "DDMMYYYY"); "|";                                                                        '11-DataEntrada
                        Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                                  '12-Total Nota
                        Print #1, Trim(PFormat(TblCons100("IndPgto"), "#")); "|";                                                                     '13-9/Sem Pagamento 0/A Vista 1/A Prazo
                        Print #1, Trim(PFormat((TblCons100("Desconto") + TblCons100("OutrosDescontos")), "9999999999#,##")); "|";                     '14-Desconto
                        Print #1, "0,00"; "|";                                                                                                        '15-Desconto Zfmanaus
                        If Trim(Right(TblCons100("CFOP"), 3)) <> "929" Then
                            SQL = "SELECT SUM(ValorGlobal) AS ValorMerc FROM VendaPedidoItem WHERE Registro = " + MSqlStr(TblCons100("Registro"))
                            Set TblConsulta = AbreTabela.SqlSELECT(SQL)
                            Print #1, Trim(PFormat(TblConsulta("ValorMerc"), "9999999999#,##")); "|";                                                 '16-ValorTotalMercadoria
                        Else
                            Print #1, Trim(PFormat("0", "9999999999#,##")); "|";                                                                      '16-ValorTotal
                        End If
                        If TblCons100("SegFrete") <> 0 Then
                            Print #1, "2"; "|";                                                                                                       '17-Frete Destinatario
                        Else
                            Print #1, "9"; "|";                                                                                                       '18-Frete Emitente
                        End If
                        Print #1, MNull(Trim(PFormat(TblCons100("SegFrete"), "9999999999#,##"))); "|";                                                '19-ValorFrete
                        Print #1, "0,00"; "|";                                                                                                        '20-ValorSeguro
                        Print #1, Trim(PFormat(TblCons100("DespAces"), "9999999999#,##")); "|";                                                       '21-ValorDespesa
                        Print #1, Trim(PFormat(TblCons100("BaseIcms"), "9999999999#,##")); "|";                                                       '22-ValorBaseIcms
                        Print #1, Trim(PFormat(TblCons100("Icms"), "9999999999#,##")); "|";                                                           '23-Icms
                        BaseIcmsSt = MVal(0)
                        Set TblCons = Nothing
                        Print #1, Trim(PFormat(BaseIcmsSt, "9999999999#,##")); "|";                                                                   '24-BaseIcmsSt
                        '*********************************************************************************************************
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                            '25-Icms St
                        Print #1, Trim(PFormat(TblCons100("Ipi"), "9999999999#,##")); "|";                                                            '26-Ipi
                        Print #1, Trim(PFormat(PisImposto, "9999999999#,##")); "|";                                                                   '27-Pis
                        Print #1, Trim(PFormat(CofinsImposto, "9999999999#,##")); "|";                                                                '28-Cofins
                        Print #1, Trim(PFormat(PisST, "9999999999#,##")); "|";                                                                        '29-Pis St
                        Print #1, Trim(PFormat(CofinsST, "9999999999#,##")); "|"                                                                      '30-Cofins St
                    End If
                End If
                '*****************************************************************************************************************
                '********************************* REGISTRO C110 *****************************************************************
                '*****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO C110"
                LblMns.Caption = "REGISTRO C110-Obs.Fiscal": DoEvents
                '*****************************************************************************************************************
                If Apuracao = False Then
                    SQL = " SELECT       Registro,ObservacaoFiscal FROM VendaPedido" + Chr(13)
                    SQL = SQL + " WHERE Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                    Set TblCons110 = AbreTabela.SqlSELECT(SQL)
                    '*************************************************************************************************************
                    If MNull(TblCons110("ObservacaoFiscal")) <> "" Then
                        Print #1, "|";
                        Print #1, "C110"; "|";                                                                                                        '01-Tipo
                        Print #1, Right(TblCons110("Registro"), 6); "|";                                                                              '02-Registro
                        Print #1, Mid(MNull(TblCons110("ObservacaoFiscal")), 256); "|"                                                                '03-Texto
                        '*********************************************************************************************************
                        RC = RC + 1
                        RC110 = RC110 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        '*********************************************************************************************************
                    End If
                    Set TblCons110 = Nothing
                End If
                '*****************************************************************************************************************
                '********************************* REGISTRO C111 *****************************************************************
                '*****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO C111"
                LblMns.Caption = "REGISTRO C111-Processo Judicial": DoEvents
                '*****************************************************************************************************************
                If Apuracao = False And PisImposto > 0 Then
                    SQL = " SELECT * FROM LivSpedPisCofinsC111" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons100("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Inicio < = " + MSqlDat(TblCons100("DocumentoData")) + Chr(13)
                    SQL = SQL + " AND   Termino > = " + MSqlDat(TblCons100("DocumentoData")) + Chr(13)
                    Set TblCons111 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons111.EOF) Then
                        TblCons111.MoveFirst
                        While Not (TblCons111.EOF)
                            Print #1, "|";
                            Print #1, "C111"; "|";                                                                                                    '01-Tipo
                            Print #1, TblCons111("Processo"); "|";                                                                                    '02-Processo
                            Print #1, TblCons111("Origem"); "|"                                                                                       '03-Origem
                            '*****************************************************************************************************
                            RC = RC + 1
                            RC111 = RC111 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '*****************************************************************************************************
                            TblCons111.MoveNext
                        Wend
                    End If
                    Set TblCons111 = Nothing
                End If
                '*****************************************************************************************************************
                SQL = " SELECT      " + Chr(13)
                SQL = SQL + " V.DataPedido AS DataPedido," + Chr(13)
                SQL = SQL + " V.Registro AS Registro," + Chr(13)
                SQL = SQL + " V.Nota AS Fatura," + Chr(13)
                SQL = SQL + " SUM(P.Valor) AS Valor" + Chr(13)
                SQL = SQL + " FROM VendaPedido V,VendaPedidoParcela P" + Chr(13)
                SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
                SQL = SQL + " AND   V.Registro = P.Registro" + Chr(13)
                SQL = SQL + " AND   P.Registro IN (SELECT       VR.Registro" + Chr(13)
                SQL = SQL + "                      FROM  VendaPedido VR,VendaPedidoParcela PR" + Chr(13)
                SQL = SQL + "                      WHERE VR.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + "                      AND   VR.EntSai = " + MSqlStr("S") + Chr(13)
                SQL = SQL + "                      AND   VR.Registro = PR.Registro" + Chr(13)
                SQL = SQL + "                      AND   PR.Vencimento > VR.DataPedido" + Chr(13)
                SQL = SQL + "                      AND   VR.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + "                      )" + Chr(13)
                SQL = SQL + " GROUP BY V.DataPedido,V.Registro,V.Nota" + Chr(13)
                SQL = SQL + " ORDER BY V.DataPedido,V.Registro,V.Nota"
                '*****************************************************************************************************************
                '********************************* REGISTRO C170 *****************************************************************
                '*****************************************************************************************************************
                AcSeq = ""
                '*****************************************************************************************************************
                SQL = " SELECT      " + Chr(13)
                SQL = SQL + " V.Registro AS Registro," + Chr(13)
                SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                SQL = SQL + " V.TipoMovimento AS TipoMovimento," + Chr(13)
                SQL = SQL + " V.Nota AS Nota," + Chr(13)
                SQL = SQL + " I.Produto AS Produto," + Chr(13)
                SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                SQL = SQL + " P.Nome AS ProdutoNome," + Chr(13)
                SQL = SQL + " DECODE(I.Quantidade,0,1,I.Quantidade) AS Quantidade," + Chr(13)
                SQL = SQL + " P.Unidade AS ProdutoUn," + Chr(13)
                SQL = SQL + " I.SegFrete AS SegFrete," + Chr(13)
                SQL = SQL + " I.Total AS Total," + Chr(13)
                SQL = SQL + " I.ValorGlobal AS ValorGlobal," + Chr(13)
                SQL = SQL + " I.Desconto AS Desconto," + Chr(13)
                SQL = SQL + " I.Cst AS Situacao," + Chr(13)
                SQL = SQL + " I.CstIpi AS SituacaoIpi," + Chr(13)
                SQL = SQL + " I.CstPis AS SituacaoPis," + Chr(13)
                SQL = SQL + " I.CstCofins AS SituacaoCofins," + Chr(13)
                SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
                SQL = SQL + " I.Icms AS Icms," + Chr(13)
                SQL = SQL + " I.ValorIcms AS VrIcms," + Chr(13)
                SQL = SQL + " I.BaseIcms AS BaseIcms," + Chr(13)
                SQL = SQL + " I.BaseST AS BaseST," + Chr(13)
                SQL = SQL + " I.IcmsST AS IcmsST," + Chr(13)
                SQL = SQL + " I.ValorST AS ValorST," + Chr(13)
                SQL = SQL + " I.BaseIpi AS BaseIpi," + Chr(13)
                SQL = SQL + " I.Ipi AS Ipi," + Chr(13)
                SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                SQL = SQL + " NVL(P.CreditoPis,'4') AS CreditoPis," + Chr(13)
                SQL = SQL + " I.AliquotaPis AS CreditoPisPer," + Chr(13)
                SQL = SQL + " I.Pis AS ValorPis," + Chr(13)
                SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                SQL = SQL + " NVL(P.CreditoCofins,'4') AS CreditoCofins," + Chr(13)
                SQL = SQL + " I.AliquotaCofins AS CreditoCofinsPer," + Chr(13)
                SQL = SQL + " I.Cofins AS ValorCofins," + Chr(13)
                SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
                SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.DataPedido) AS NatRec" + Chr(13)
                SQL = SQL + " FROM VendaPedido v," + Chr(13)
                SQL = SQL + " VendaPedidoItem I," + Chr(13)
                SQL = SQL + " CadTipoMovimento T," + Chr(13)
                SQL = SQL + " CadProduto P," + Chr(13)
                SQL = SQL + " LivCfop L" + Chr(13)
                SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                SQL = SQL + " AND   V.TipoMovimento = T.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Quantidade >= 0" + Chr(13)
                SQL = SQL + " AND   V.Registro =  " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
                SQL = SQL + " ORDER BY V.DataPedido,V.Registro,I.Produto"
                Set TblCons170 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons170.EOF) Then
                    '*************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO C170 "
                    LblMns.Caption = "REGISTRO C170-Pedido Produtos": DoEvents
                    '*************************************************************************************************************
                    TblCons170.MoveFirst
                    While Not (TblCons170.EOF)
                        Quantidade# = TblCons170("Quantidade")
                        AliquotaIpi# = TblCons170("Ipi")
                        PisValor# = MVal(TblCons170("PisBase")) * MVal(TblCons170("CreditoPisPer")) / 100
                        PisValorReal# = PisValor# / Quantidade#
                        CofinsValorReal# = CofinsValor# / Quantidade#
                        CofinsValor# = MVal(TblCons170("CofinsBase")) * MVal(TblCons170("CreditoCofinsPer")) / 100
                        '*********************************************************************************************************
                        If Apuracao = False Then
                            If AcSeq <> TblCons170("Registro") Then
                                AcSeq = TblCons170("Registro")
                                Sequencia = 0
                            End If
                            Sequencia = Sequencia + 1
                            '*****************************************************************************************************
                            If TblCons170("PisBase") <> TblCons170("Total") And TblCons170("PisBase") <> 0 And (TblCons170("SituacaoPis") = "01") Then
                               ValorIcms = TblCons170("VrIcms")
                            Else
                               ValorIcms = 0
                            End If
                            '*****************************************************************************************************
                            Print #1, "|";
                            Print #1, "C170"; "|";                                                                                                    '01-Tipo
                            Print #1, Trim(PFormat(Sequencia, "999999")); "|";                                                                        '02-Sequencia
                            Print #1, Trim(TblCons170("Referencia")); "|";                                                                            '03-Produto
                            Print #1, Trim(TblCons170("ProdutoNome")); "|";                                                                           '04-ProdutoNome
                            Print #1, Trim(PFormat(Quantidade#, "9999999999#,#####")); "|";                                                           '05-Quantidade
                            Print #1, Trim(TblCons170("ProdutoUn")); "|";                                                                             '06-ProdutoUn
                            Print #1, Trim(PFormat(TblCons170("ValorGlobal"), "9999999999#,##")); "|";                                                '07-ValorTotal
                            If ProcDescIcms = False Then
                                'Print #1, Trim(PFormat(TblCons170("Desconto") + ValorIcms, "9999999999#,##")); "|";                                  '08-Desconto
                                 Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";                                              '08-Desconto
                            Else
                                If TblCons100("EntSai") = "E" Then
                                    Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";
                                Else
                                    If ChkTributadoC111 = True And TblCons170("Situacao") = "01" Then
                                       'Print #1, Trim(PFormat(TblCons170("Desconto") + TblCons170("VrIcms"), "9999999999#,##")); "|";
                                        Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";
                                    Else
                                        Print #1, Trim(PFormat(TblCons170("Desconto"), "9999999999#,##")); "|";
                                    End If
                                End If
                            End If
                            Print #1, "0"; "|";                                                                                                       '09-MovEstoque 0 Sim 1 Não
                            Print #1, MNull(Trim(TblCons170("Situacao"))); "|";                                                                       '10-ProdutoSituacao
                            Print #1, Trim(TblCons170("Cfop")); "|";                                                                                  '11-Cfop
                            Print #1, Trim(TblCons170("TipoMovimento")); "|";                                                                         '12-Cod.Nat.Operação
                            Print #1, Trim(PFormat(TblCons170("BaseIcms"), "9999999999#,##")); "|";                                                   '13-BaseIcms
                            Print #1, Trim(PFormat(TblCons170("Icms"), "9999999999#,##")); "|";                                                       '14-Aliquota
                            Print #1, Trim(PFormat(TblCons170("VrIcms"), "9999999999#,##")); "|";                                                     '15-VrIcms
                            Print #1, Trim(PFormat(TblCons170("BaseST"), "9999999999#,##")); "|";                                                     '16-BaseIcmsSt
                            Print #1, Trim(PFormat(TblCons170("IcmsST"), "9999999999#,##")); "|";                                                     '17-AliquotasT
                            Print #1, Trim(PFormat(TblCons170("ValorST"), "9999999999#,##")); "|";                                                    '18-ValorSt
                            If TipoOracle = "INDUSTRIA" Then
                                Print #1, "0"; "|";                                                                                                   '19-Recolhimento Ipi : 0 Mensal 1 deCENDIaL
                                Print #1, MNull(Trim(TblCons170("SituacaoIpi"))); "|";                                                                '20-Cod.St Ipi
                                Print #1, "|";                                                                                                        '21-Cod.Enquadramento
                            Else
                                Print #1, "0"; "|";
                                Print #1, MNull(Trim(TblCons170("SituacaoIpi"))); "|";
                                Print #1, "|";
                            End If
                            Print #1, Trim(PFormat(TblCons170("BaseIpi"), "9999999999#,##")); "|";                                                    '22-BaseIpi
                            Print #1, Trim(PFormat(AliquotaIpi#, "9999999999#,##")); "|";                                                             '23-AliquotaIpi
                            Print #1, Trim(PFormat(TblCons170("Ipi"), "9999999999#,##")); "|";                                                        '24-ValorIpi
                            Print #1, TblCons170("SituacaoPis"); "|";                                                                                 '25-Cod.St Pis
                            Print #1, Trim(PFormat(TblCons170("PisBase"), "9999999999#,##")); "|";                                                    '26-BasePis
                            Print #1, Trim(PFormat(MVal(TblCons170("CreditoPisPer")), "99999999#,####")); "|";                                        '27-AliquotaPis
                            Print #1, "|";                                                                                                            '28-QuantidadePis
                            Print #1, "|";                                                                                                            '29-PisValorReal
                            '*****************************************************************************************************
                            Print #1, Trim(PFormat(TblCons170("ValorPis"), "9999999999#,##")); "|";                                                   '30-ValorPis
                            Print #1, TblCons170("SituacaoCofins"); "|";                                                                              '31-Cod.St Cofins
                            Print #1, Trim(PFormat(TblCons170("CofinsBase"), "9999999999#,##")); "|";                                                 '32-BaseCofins
                            Print #1, Trim(PFormat(MVal(TblCons170("CreditoCofinsPer")), "99999999#,####")); "|";                                     '33-AliquotaCofins
                            Print #1, "|";                                                                                                            '34-QuantidadeCofins
                            Print #1, "|";                                                                                                            '35-CofinsValorReal
                            '*****************************************************************************************************
                            Print #1, Trim(PFormat(TblCons170("ValorCofins"), "9999999999#,##")); "|";                                                '36-ValorCofins
                            Print #1, TblCons170("ContaContabil"); "|"                                                                                '37-Cta.Contabil
                            '*****************************************************************************************************
                            RC = RC + 1
                            RC170 = RC170 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                        End If
                        If Apuracao = True Then
                            ApEmpresa = EmpresaBase
                            ApData = TblCons100("Data")
                            ApCfop = MNull(TblCons170("Cfop"))
                            ApCstPis = MNull(TblCons170("SituacaoPis"))
                            If ApCstPis = "" Then
                                MsgBox "Nota de saida " + TblCons170("Nota") + ", está com CstPis/Cofins nulo no produto " + TblCons170("Produto"), vbExclamation, "Atenção !!!"
                            End If
                            ApAliqPis = MVal(TblCons170("CreditoPisPer"))
                            ApBasePis = TblCons170("PisBase")
                            ApPis = MVal(TblCons170("ValorPis"))
                            ApCstCofins = MNull(TblCons170("SituacaoCofins"))
                            ApAliqCofins = MVal(TblCons170("CreditoCofinsPer"))
                            ApBaseCofins = MVal(TblCons170("CofinsBase"))
                            ApCofins = MVal(TblCons170("ValorCofins"))
                            ApBaseCred = MNull(TblCons170("CodBaseCred"))
                            ApRegFiscal = MNull(TblCons100("RegFiscal"))
                            ApNatRec = MNull(TblCons170("NatRec"))
                            If ApNatRec = "" Then
                                MsgBox "ApNatRec Nula Produto : " + TblCons170("Produto") + " Pedido : " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                            End If
                            ApOrigem = "C170"
                            ApValorTrib = TblCons170("PisBase")
                            If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                                ApCodCont = "01"
                            Else
                                ApCodCont = "51"
                            End If
                            If ApCstPis = "05" Then
                                ApCodCont = "31"
                            End If
                            ApTotal = PFormat(MVal(TblCons170("ValorGlobal")), "999999999#,##")
                            ApValorNaoTrib = PFormat(MVal(TblCons170("ValorGlobal")) - MVal(TblCons170("PisBase")), "9999999999#,##")
                            ApSistema = TblCons100("Registro")
                            ApProduto = TblCons170("Referencia")
                            If Not (ApCstPis = "" Or ApCstCofins = "") Then
                                '*************************************************************************************************
                                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                                '*************************************************************************************************
                            End If
                        End If
                        TblCons170.MoveNext
                        '*********************************************************************************************************
                    Wend
                End If
                Set TblCons170 = Nothing
                '*****************************************************************************************************************
                TblCons100.MoveNext
                '*****************************************************************************************************************
                If Apuracao = False Then
                    RC = RC + 1
                    RC100 = RC100 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
            Wend
        End If
        Set TblCons100 = Nothing
        '*************************************************************************************************************************
        '***************************************** NOTAS FISCAIS INUTILIZADAS ****************************************************
        '*************************************************************************************************************************
        If Apuracao = False Then
            '*********************************************************************************************************************
            SQL = " SELECT * FROM NotaInutilizada" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            Set TblCons100 = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            If Not (TblCons100.EOF) Then
                TblCons100.MoveFirst
                While Not (TblCons100.EOF)
                    Print #1, "|";
                    Print #1, "C100"; "|";                                                                                                            '01-Tipo
                    Print #1, "1"; "|";
                    Print #1, "0"; "|";                                                                                                               '03-0 Propria 1 Terceiros
                    Print #1, "|";                                                                                                                    '04-Codigo
                    Print #1, "55"; "|";                                                                                                              '05-Modelo Nf
                    Print #1, "05"; "|";                                                                                                              '06-00-Normal/02-Cancelado/04-deNegado/05-Inutilizada/06-Complementar
                    Print #1, TblCons100("Serie"); "|";                                                                                               '07-Serie
                    Print #1, PFormat(TblCons100("Nota"), "#########"); "|";                                                                          '08-Numero Nf
                    Print #1, "|";                                                                                                                    '09-ChaveNfe
                    Print #1, "|";                                                                                                                    '10-DocumentoData
                    Print #1, "|";                                                                                                                    '11-DataEntrada
                    Print #1, "|";                                                                                                                    '12-Total Nota
                    Print #1, "|";                                                                                                                    '13-A Prazo
                    Print #1, "|";                                                                                                                    '14-Desconto
                    Print #1, "|";                                                                                                                    '15-Desconto Zfmanaus
                    Print #1, "|";                                                                                                                    '16-ValorTotal
                    Print #1, "|";                                                                                                                    '17-Frete Destinatario
                    Print #1, "|";                                                                                                                    '19-ValorFrete
                    Print #1, "|";                                                                                                                    '20-ValorSeguro
                    Print #1, "|";                                                                                                                    '21-ValorDespesa
                    Print #1, "|";                                                                                                                    '22-ValorBaseIcms
                    Print #1, "|";                                                                                                                    '23-Icms
                    Print #1, "|";                                                                                                                    '24-BaseIcmsSt
                    Print #1, "|";                                                                                                                    '25-Icms St
                    Print #1, "|";                                                                                                                    '26-Ipi
                    Print #1, "|";                                                                                                                    '27-Pis
                    Print #1, "|";                                                                                                                    '28-Cofins
                    Print #1, "|";                                                                                                                    '29-Pis St
                    Print #1, "|"                                                                                                                     '30-Cofins St
                    '*************************************************************************************************************
                    RC = RC + 1
                    RC100 = RC100 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '*************************************************************************************************************
                    TblCons100.MoveNext
                Wend
            End If
        End If
    End If
End Sub
Private Sub Registro_C100_Nfce()
    '*****************************************************************************************************************************
    Dim ProcDescIcms                                                                As Boolean
    '*****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(TxtDataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        ProcDescIcms = True
    Else
        ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(EmpresaBase)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    If ChkGera(2).Value Then
        '*************************************************************************************************************************
        '***************************************** REGISTRO C100 *****************************************************************
        '*************************************************************************************************************************
        SQL = "  SELECT *" + Chr(13)
        SQL = SQL + "  FROM(" + Chr(13)
        SQL = SQL + "         SELECT" + Chr(13)
        SQL = SQL + "         V.Registro," + Chr(13)
        SQL = SQL + "         V.Empresa," + Chr(13)
        SQL = SQL + "         NULL AS DocumentoEmitente," + Chr(13)
        SQL = SQL + "         'CE' AS DocumentoEspecie," + Chr(13)
        SQL = SQL + "         'S'  AS EntSai," + Chr(13)
        SQL = SQL + "         NULL AS CanceladoOk," + Chr(13)
        SQL = SQL + "         NULL AS InfComplementar," + Chr(13)
        SQL = SQL + "         V.Ecf AS DocumentoSerie," + Chr(13)
        SQL = SQL + "         '00'  AS SituacaoDocFiscal," + Chr(13)
        SQL = SQL + "         LPAD(VC.Cupom,9,'0')AS Documento," + Chr(13)
        SQL = SQL + "         VN.Chave_Acesso AS ChaveNfe," + Chr(13)
        SQL = SQL + "         '2' AS IndPgto," + Chr(13)
        SQL = SQL + "         V.Data AS DocumentoData," + Chr(13)
        SQL = SQL + "         V.Data AS Data," + Chr(13)
        SQL = SQL + "         V.ValorContabil AS ValorContabilCapa," + Chr(13)
        SQL = SQL + "         V.ValorGlobal," + Chr(13)
        SQL = SQL + "         '5102' AS Cfop," + Chr(13)
       'Processo#00266583
        SQL = SQL + "         SUM(VC.Desconto) AS Desconto," + Chr(13)
        SQL = SQL + "         SUM(VC.Total) AS ValorContabil," + Chr(13)
        SQL = SQL + "         (SUM(VC.Desconto)+SUM(VC.Total)) AS ValorMerc," + Chr(13)
        SQL = SQL + "         0 AS SegFrete," + Chr(13)
        SQL = SQL + "         0 AS DespAces," + Chr(13)
       'Processo#00266583
        SQL = SQL + "         SUM(VC.BaseIcms) AS BaseIcms," + Chr(13)
        SQL = SQL + "         SUM(VC.Valoricms) AS Icms," + Chr(13)
        SQL = SQL + "         0 AS IcmsSt," + Chr(13)
        SQL = SQL + "         0 AS ipi," + Chr(13)
       'Processo#00266583
        SQL = SQL + "         SUM(VC.Pis) AS ValorPis," + Chr(13)
        SQL = SQL + "         SUM(VC.Cofins) as ValorCofins," + Chr(13)
        SQL = SQL + "         SUM((SELECT Nvl(SUM(I.Pis),0)FROM VendaEcfCupomItem I,CadProduto P  WHERE I.Registro = VC.Registro AND I.Cupom = VC.Cupom AND I.Produto = VC.Produto AND I.Produto = P.Codigo AND P.CreditoPis = '3'))AS ValorPisSt," + Chr(13)
        SQL = SQL + "         SUM((SELECT Nvl(SUM(I.Cofins),0)FROM VendaEcfCupomItem I,CadProduto P  WHERE I.Registro = V.Registro AND I.Cupom = VC.Cupom AND I.Produto = VC.Produto AND I.Produto = P.Codigo AND P.CreditoPis = '3'))AS ValorCofinsSt," + Chr(13)
        SQL = SQL + "         NULL AS Observacao" + Chr(13)
       'Processo#00266583
        SQL = SQL + "         FROM VendaEcf V,VendaEcfCupomItem VC," + Chr(13)
        SQL = SQL + "              (SELECT  REGISTRO,CUPOM,Chave_Acesso FROM  VENDAECFCUPOMNFCE WHERE OPERACAO = '102' AND SUBSTR(Chave_Acesso,21,2)= '65'" + Chr(13)
        SQL = SQL + "               MINUS" + Chr(13)
        SQL = SQL + "               SELECT  REGISTRO,CUPOM,Chave_Acesso FROM  VENDAECFCUPOMNFCE WHERE OPERACAO = '103' AND SUBSTR(Chave_Acesso,21,2)= '65'" + Chr(13)
        SQL = SQL + "              ) VN" + Chr(13)
        SQL = SQL + "         WHERE V.Registro = VC.Registro" + Chr(13)
        SQL = SQL + "         AND   V.Registro = VN.Registro" + Chr(13)
        SQL = SQL + "         AND   VC.Cupom = VN.Cupom" + Chr(13)
        SQL = SQL + "         AND   V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "         AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "         AND   V.Ecf IN(SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(EmpresaBase) + ")" + Chr(13)
       'Processo#00266583
        SQL = SQL + "         AND EXISTS (SELECT 1 FROM VENDAECFCUPOM C WHERE C.REGISTRO = VC.REGISTRO AND C.CUPOM = VC.CUPOM AND C.SITUACAO = '00')" + Chr(13)
        SQL = SQL + "         AND   SUBSTR(VC.Chave_Acesso, 21, 2) = '65'" + Chr(13)
        SQL = SQL + "         AND   V.GerencialOk IS NULL" + Chr(13)
       'Processo#00266583
        SQL = SQL + "         GROUP BY V.Registro,V.Empresa,V.Ecf,VC.Cupom,VN.Chave_Acesso,V.Data,V.ValorContabil,V.ValorGlobal" + Chr(13)
        If ChkCancDesc.Value = 1 Then
            '*********************************************************************************************************************
            '************************************* CANCELADOS ********************************************************************
            '*********************************************************************************************************************
            SQL = SQL + "         UNION ALL " + Chr(13)
            SQL = SQL + "         SELECT" + Chr(13)
            SQL = SQL + "         V.Registro," + Chr(13)
            SQL = SQL + "         V.Empresa," + Chr(13)
            SQL = SQL + "         NULL AS DocumentoEmitente," + Chr(13)
            SQL = SQL + "         'CE' AS DocumentoEspecie," + Chr(13)
            SQL = SQL + "         'S'  AS EntSai," + Chr(13)
            SQL = SQL + "         NULL AS CanceladoOk," + Chr(13)
            SQL = SQL + "         NULL AS InfComplementar," + Chr(13)
            SQL = SQL + "         V.Ecf AS DocumentoSerie," + Chr(13)
            SQL = SQL + "         '02'  AS SituacaoDocFiscal," + Chr(13)
            SQL = SQL + "         LPAD(VC.Cupom,9,'0')AS Documento," + Chr(13)
            SQL = SQL + "         VN.Chave_Acesso AS ChaveNfe," + Chr(13)
            SQL = SQL + "         '2' AS IndPgto," + Chr(13)
            SQL = SQL + "         V.Data AS DocumentoData," + Chr(13)
            SQL = SQL + "         V.Data AS Data," + Chr(13)
            SQL = SQL + "         0 AS ValorContabilCapa," + Chr(13)
            SQL = SQL + "         0 AS ValorGlobal," + Chr(13)
            SQL = SQL + "         '5102' AS Cfop," + Chr(13)
            SQL = SQL + "         0 AS Desconto," + Chr(13)
            SQL = SQL + "         0 AS  ValorContabil," + Chr(13)
            SQL = SQL + "         0 AS  ValorMerc," + Chr(13)
            SQL = SQL + "         0 AS SegFrete," + Chr(13)
            SQL = SQL + "         0 AS DespAces," + Chr(13)
            SQL = SQL + "         0 AS  BaseIcms," + Chr(13)
            SQL = SQL + "         0 AS  Icms," + Chr(13)
            SQL = SQL + "         0 AS IcmsSt," + Chr(13)
            SQL = SQL + "         0 AS ipi," + Chr(13)
            SQL = SQL + "         0 AS  ValorPis," + Chr(13)
            SQL = SQL + "         0 AS  ValorCofins," + Chr(13)
            SQL = SQL + "         0 AS  ValorPisSt," + Chr(13)
            SQL = SQL + "         0 AS  ValorCofinsSt," + Chr(13)
            SQL = SQL + "         NULL AS Observacao" + Chr(13)
            SQL = SQL + "         FROM VendaEcf V,VendaEcfCupom VC,VendaEcfCupomNfce VN" + Chr(13)
            SQL = SQL + "         WHERE V.Registro = VC.Registro" + Chr(13)
            SQL = SQL + "         AND   V.Registro = VN.Registro" + Chr(13)
            SQL = SQL + "         AND   VC.Cupom = VN.Cupom" + Chr(13)
            SQL = SQL + "         AND   V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + "         AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + "         AND   V.Ecf IN(SELECT Ecf FROM LivEcf WHERE Tipo = '65' AND Empresa = " + MSqlStr(EmpresaBase) + ")" + Chr(13)
            SQL = SQL + "         AND   SUBSTR(VN.Chave_Acesso,21,2)= '65'" + Chr(13)
            SQL = SQL + "         AND   VN.Operacao = '103'" + Chr(13)
            SQL = SQL + "         AND   VC.Situacao = " + MSqlStr("02") + Chr(13)
            SQL = SQL + "         AND   V.GerencialOk IS NULL" + Chr(13)
           'SQL = SQL + "         AND   VC.Chave_Acesso= '35250103688316000106650810008365911596722040'"
            SQL = SQL + "         GROUP BY V.Registro,V.Empresa,V.Ecf,VC.Cupom,VN.Chave_Acesso,V.Data,V.ValorContabil,V.ValorGlobal,VC.Total" + Chr(13)
        End If
        SQL = SQL + ") A" + Chr(13)
        SQL = SQL + "  ORDER BY Data,Registro"
        '*************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        DoEvents
        '*************************************************************************************************************************
        Set TblCons100 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons100.EOF) Then
            TblCons100.MoveFirst
            While Not (TblCons100.EOF)
                '*****************************************************************************************************************
                Me.Caption = "Processando:REGISTRO C100 "
                LblMns.Caption = "REGISTRO C100-Nfce": DoEvents
                '*****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                DoEvents
                '*****************************************************************************************************************
                SQL = " SELECT Extemporaneo FROM VendaEcf" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons100("Registro")) + Chr(13)
                Set TblConsExtemporaneo = AbreTabela.SqlSELECT(SQL)
                If MNull(TblConsExtemporaneo("Extemporaneo")) <> "" Then
                    SituacaoDocFiscal = "01"
                Else
                    SituacaoDocFiscal = PFormat(TblCons100("SituacaoDocFiscal"), "##")
                End If
                Set TblConsExtemporaneo = Nothing
                '*****************************************************************************************************************
                If Apuracao = False Then
                    If SituacaoDocFiscal = "00" Then
                        Print #1, "|";
                        Print #1, "C100"; "|";                                                                                                        '01-Tipo
                        Print #1, "1"; "|";                                                                                                           '02-0 Entrada 1 Saida
                        Print #1, "0"; "|";                                                                                                           '03-0 Propria 1 Terceiros
                        Print #1, "|";                                                                                                                '04-Codigo
                        Print #1, "65"; "|";                                                                                                          '05-Modelo Nf
                        Print #1, SituacaoDocFiscal; "|";                                                                                             '06-00-Normal/01-Extemporaneo/02-Cancelado/06-Complementar
                        Print #1, TblCons100("DocumentoSerie"); "|";                                                                                  '07-Serie
                        Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                                 '08-Numero Nf
                        Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                           '09-ChaveNfe
                        Print #1, Format(TblCons100("DocumentoData"), "DDMMYYYY"); "|";                                                               '10-DocumentoData
                        Print #1, Format(TblCons100("Data"), "DDMMYYYY"); "|";                                                                        '11-DataEntrada
                        Print #1, Trim(PFormat(TblCons100("ValorContabil"), "9999999999#,##")); "|";                                                  '12-Total Nota
                        Print #1, Trim(PFormat(TblCons100("IndPgto"), "#")); "|";                                                                     '13-9/Sem Pagamento 0/A Vista 1/A Prazo
                        Print #1, Trim(PFormat(TblCons100("Desconto"), "9999999999#,##")); "|";                                                       '14-Desconto
                        Print #1, "0,00"; "|";                                                                                                        '15-Desconto Zfmanaus
                        Print #1, Trim(PFormat(TblCons100("ValorMerc"), "9999999999#,##")); "|";                                                      '16-ValorTotalMercadoria
                        Print #1, "9"; "|";                                                                                                           '18-Frete Emitente
                        Print #1, MNull(Trim(PFormat(TblCons100("SegFrete"), "9999999999#,##"))); "|";                                                '19-ValorFrete
                        Print #1, "0,00"; "|";                                                                                                        '20-ValorSeguro
                        Print #1, Trim(PFormat(TblCons100("DespAces"), "9999999999#,##")); "|";                                                       '21-ValorDespesa
                        Print #1, Trim(PFormat(TblCons100("BaseIcms"), "9999999999#,##")); "|";                                                       '22-ValorBaseIcms
                        Print #1, Trim(PFormat(TblCons100("Icms"), "9999999999#,##")); "|";                                                           '23-Icms
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                            '24-BaseIcmsSt
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                            '25-Icms St
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                            '26-Ipi
                        Print #1, Trim(PFormat(TblCons100("ValorPis"), "9999999999#,##")); "|";                                                       '27-Pis
                        Print #1, Trim(PFormat(TblCons100("ValorCofins"), "9999999999#,##")); "|";                                                    '28-Cofins
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                            '29-Pis St
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|"                                                                             '30-Cofins St
                    Else
                        Print #1, "|";
                        Print #1, "C100"; "|";                                                                                                        '01-Tipo
                        Print #1, "1"; "|";                                                                                                           '02-0 Entrada 1 Saida
                        Print #1, "0"; "|";                                                                                                           '03-0 Propria 1 Terceiros
                        Print #1, "|";                                                                                                                '04-Codigo
                        Print #1, "65"; "|";                                                                                                          '05-Modelo Nf
                        Print #1, SituacaoDocFiscal; "|";                                                                                             '06-00-Normal/01-Extemporaneo/02-Cancelado/06-Complementar
                        Print #1, TblCons100("DocumentoSerie"); "|";                                                                                  '07-Serie
                        Print #1, PFormat(TblCons100("Documento"), "#########"); "|";                                                                 '08-Numero Nf
                        Print #1, MNull(Trim(TblCons100("ChaveNFe"))); "|";                                                                           '09-ChaveNfe
                        Print #1, "|";                                                                                                                '10-DocumentoData
                        Print #1, "|";                                                                                                                '11-DataEntrada
                        Print #1, "|";                                                                                                                '12-Total Nota
                        Print #1, "|";                                                                                                                '13-9/Sem Pagamento 0/A Vista 1/A Prazo
                        Print #1, "|";                                                                                                                '14-Desconto
                        Print #1, "|";                                                                                                                '15-Desconto Zfmanaus
                        Print #1, "|";                                                                                                                '16-ValorTotalMercadoria
                        Print #1, "|";                                                                                                                '18-Frete Emitente
                        Print #1, "|";                                                                                                                '19-ValorFrete
                        Print #1, "|";                                                                                                                '20-ValorSeguro
                        Print #1, "|";                                                                                                                '21-ValorDespesa
                        Print #1, "|";                                                                                                                '22-ValorBaseIcms
                        Print #1, "|";                                                                                                                '23-Icms
                        Print #1, "|";                                                                                                                '24-BaseIcmsSt
                        Print #1, "|";                                                                                                                '25-Icms St
                        Print #1, "|";                                                                                                                '26-Ipi
                        Print #1, "|";                                                                                                                '27-Pis
                        Print #1, "|";                                                                                                                '28-Cofins
                        Print #1, "|";                                                                                                                '29-Pis St
                        Print #1, "|"                                                                                                                 '30-Cofins St
                    End If
                    '*************************************************************************************************************
                    RC = RC + 1
                    RC100 = RC100 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '*************************************************************************************************************
                    '***************************** REGISTRO C111 *****************************************************************
                    '*************************************************************************************************************
                    Me.Caption = "Processando:REGISTRO C111"
                    LblMns.Caption = "REGISTRO C111-Processo Judicial": DoEvents
                    '*************************************************************************************************************
                    If Apuracao = False And TblCons100("ValorPis") > 0 Then
                        SQL = " SELECT * FROM LivSpedPisCofinsC111" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons100("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Inicio < = " + MSqlDat(TblCons100("DocumentoData")) + Chr(13)
                        SQL = SQL + " AND   Termino > = " + MSqlDat(TblCons100("DocumentoData")) + Chr(13)
                        Set TblCons111 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons111.EOF) Then
                            TblCons111.MoveFirst
                            While Not (TblCons111.EOF)
                                Print #1, "|";
                                Print #1, "C111"; "|";                                                                                                '01-Tipo
                                Print #1, TblCons111("Processo"); "|";                                                                                '02-Processo
                                Print #1, TblCons111("Origem"); "|"                                                                                   '03-Origem
                                '*************************************************************************************************
                                RC = RC + 1
                                RC111 = RC111 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                                '*************************************************************************************************
                                TblCons111.MoveNext
                            Wend
                        End If
                        Set TblCons111 = Nothing
                    End If
                    '*************************************************************************************************************
                End If
                '*****************************************************************************************************************
                '********************************* REGISTRO C175 *****************************************************************
                '*****************************************************************************************************************
                Me.Caption = "Processando:REGISTRO C175 "
                LblMns.Caption = "REGISTRO C175-Nfce": DoEvents
                '*****************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + " NVL(L.Conta,L.ContaContabil)AS ContaContabil," + Chr(13)
                SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                SQL = SQL + " I.CstPis AS Situacao," + Chr(13)
                SQL = SQL + " I.AliquotaPis AS AliquotaPis," + Chr(13)
                SQL = SQL + " I.AliquotaCofins AS AliquotaCofins," + Chr(13)
                SQL = SQL + " I.Produto AS Produto," + Chr(13)
                SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
                SQL = SQL + " FC_NatRec(SUBSTR(I.Registro,1,2),I.Produto," + MSqlDat(TblCons100("DocumentoData")) + ")AS NatRec," + Chr(13)
                SQL = SQL + " SUM(I.Total)AS ValorContabil," + Chr(13)
                SQL = SQL + " SUM(I.Desconto)AS ValorDesconto," + Chr(13)
                SQL = SQL + " SUM(I.PisBase)AS PisBase," + Chr(13)
                SQL = SQL + " SUM(I.CofinsBase)AS CofinsBase," + Chr(13)
                SQL = SQL + " SUM(I.Pis)AS Pis," + Chr(13)
                SQL = SQL + " SUM(I.Cofins)AS Cofins," + Chr(13)
                SQL = SQL + " SUM(I.ValorIcms)AS ValorIcms" + Chr(13)
                SQL = SQL + " FROM" + Chr(13)
                SQL = SQL + " VendaEcfCupomItem I," + Chr(13)
                SQL = SQL + " CadProduto P," + Chr(13)
                SQL = SQL + " LivCfop L" + Chr(13)
                SQL = SQL + " WHERE I.Registro = " + MSqlStr(TblCons100("Registro")) + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   LPAD(I.Cupom,9,'0')= " + MSqlStr(TblCons100("Documento")) + Chr(13)
                SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                SQL = SQL + " AND   I.Total > " + MSqlNum("0") + Chr(13)
                SQL = SQL + " AND   SUBSTR(I.CHAVE_ACESSO,21,2) = '65'"
                SQL = SQL + " GROUP BY" + Chr(13)
                SQL = SQL + " NVL(L.Conta,L.ContaContabil)" + "," + Chr(13)
                SQL = SQL + " I.Cfop," + Chr(13)
                SQL = SQL + " I.CstPis," + Chr(13)
                SQL = SQL + " I.AliquotaPis," + Chr(13)
                SQL = SQL + " I.AliquotaCofins," + Chr(13)
                SQL = SQL + " I.Produto," + Chr(13)
                SQL = SQL + " P.Referencia," + Chr(13)
                SQL = SQL + " L.CodBaseCred," + Chr(13)
                SQL = SQL + " FC_NatRec(SUBSTR(I.Registro,1,2),I.Produto," + MSqlDat(TblCons100("DocumentoData")) + ")"
                SQL = SQL + " ORDER BY" + Chr(13)
                SQL = SQL + " I.Cfop," + Chr(13)
                SQL = SQL + " I.CstPis," + Chr(13)
                SQL = SQL + " I.AliquotaPis," + Chr(13)
                SQL = SQL + " I.AliquotaCofins," + Chr(13)
                SQL = SQL + " I.Produto," + Chr(13)
                SQL = SQL + " P.Referencia," + Chr(13)
                SQL = SQL + " L.CodBaseCred "
                Set TblCons175 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons175.EOF) Then
                    TblCons175.MoveFirst
                    If Apuracao = False Then
                        '*********************************************************************************************************
                        Ac = TblCons175("Cfop") + TblCons175("Situacao") + PFormat(TblCons175("AliquotaPis"), "###.##") + PFormat(TblCons175("AliquotaCofins"), "###.##")
                        '*********************************************************************************************************
                        TotValorContabil = 0
                        TotValorDesconto = 0
                        TotPisBase = 0
                        TotPis = 0
                        TotCofinsBase = 0
                        TotCofins = 0
                        TotIcms = 0
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    ContaContabil = TblCons175("ContaContabil")
                    '*************************************************************************************************************
                    While Not (TblCons175.EOF)
                        If Apuracao = False Then
                            '*****************************************************************************************************
                            If MNull(Ac) <> TblCons175("Cfop") + TblCons175("Situacao") + PFormat(TblCons175("AliquotaPis"), "###.##") + PFormat(TblCons175("AliquotaCofins"), "###.##") Then
                                '*************************************************************************************************
                                If TotPisBase <> TotValorContabil And TotPisBase <> 0 And (Mid(Ac, 5, 2) = "01") Then
                                    ValorIcms = TotIcms
                                Else
                                    ValorIcms = 0
                                End If
                                '*************************************************************************************************
                                Print #1, "|";
                                Print #1, "C175"; "|";                                                                                                '01-Tipo
                                Print #1, Trim(Mid(Ac, 1, 4)); "|";                                                                                   '02-Cfop
                                Print #1, Trim(PFormat(TotValorContabil, "9999999999#,##")); "|";                                                     '03-ValorTotal
                                If ProcDescIcms = False Then
                                   'Print #1, Trim(PFormat(TotValorDesconto + ValorIcms, "9999999999#,##")); "|";                                     '04-ValorDesconto
                                    Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";                                                 '04-ValorDesconto
                                Else
                                    If ChkTributadoC111 = True And Mid(Ac, 5, 2) = "01" Then
                                       'Print #1, Trim(PFormat(TotValorDesconto + TotIcms, "9999999999#,##")); "|";
                                       'Print #1, Trim(PFormat(TotIcms, "9999999999#,##")); "|";
                                        Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";
                                    Else
                                       'Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";
                                        Print #1, ; "|";
                                    End If
                                End If
                                Print #1, Trim(Mid(Ac, 5, 2)); "|";                                                                                   '05-Situacao
                                Print #1, Trim(PFormat(TotPisBase, "9999999999#,##")); "|";                                                           '06-PisBase
                                Print #1, Trim(PFormat(Mid(Ac, 7, 6), "99#,##")); "|";                                                                '07-AliquotaPis
                                Print #1, "|";                                                                                                        '08-Base de Cálculo Pis (Em Quantidade)
                                Print #1, "|";                                                                                                        '09-Alíquota Do Pis (Em Reais)
                                Print #1, Trim(PFormat(TotPis, "9999999999#,##")); "|";                                                               '10-Pis
                                Print #1, Trim(Mid(Ac, 5, 2)); "|";                                                                                   '11-Situacao
                                Print #1, Trim(PFormat(TotCofinsBase, "9999999999#,##")); "|";                                                        '12-CofinsBase
                                Print #1, Trim(PFormat(Mid(Ac, 13, 6), "99#,##")); "|";                                                               '13-AliquotaCofins
                                Print #1, "|";                                                                                                        '14-Base de Cálculo Cofins (Em Quantidade)
                                Print #1, "|";                                                                                                        '15-Alíquota Do Cofins (Em Reais)
                                Print #1, Trim(PFormat(TotCofins, "9999999999#,##")); "|";                                                            '16-Cofins
                                Print #1, ContaContabil; "|";                                                                                         '17-Cta.Contabil
                                Print #1, "|"                                                                                                         '18-InFormação Complementar
                                '*************************************************************************************************
                                RC = RC + 1
                                RC175 = RC175 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                                '*************************************************************************************************
                                Ac = TblCons175("Cfop") + TblCons175("Situacao") + PFormat(TblCons175("AliquotaPis"), "###.##") + PFormat(TblCons175("AliquotaCofins"), "###.##")
                                '*************************************************************************************************
                                TotValorContabil = 0
                                TotValorDesconto = 0
                                TotPisBase = 0
                                TotPis = 0
                                TotCofinsBase = 0
                                TotCofins = 0
                                TotIcms = 0
                                '*************************************************************************************************
                            End If
                            '*****************************************************************************************************
                            TotValorContabil = TotValorContabil + TblCons175("ValorContabil")
                            TotValorDesconto = TotValorDesconto + TblCons175("ValorDesconto")
                            TotPisBase = TotPisBase + TblCons175("PisBase")
                            TotPis = TotPis + TblCons175("Pis")
                            TotCofinsBase = TotCofinsBase + TblCons175("CofinsBase")
                            TotCofins = TotCofins + TblCons175("Cofins")
                            TotIcms = TotIcms + TblCons175("ValorIcms")
                            '*****************************************************************************************************
                        End If
                        If Apuracao = True Then
                            ApEmpresa = EmpresaBase
                            ApData = TblCons100("DocumentoData")
                            ApCfop = MNull(TblCons175("Cfop"))
                            ApCstPis = MNull(TblCons175("Situacao"))
                            If ApCstPis = "" Then
                                MsgBox " Nfce " + TblCons100("Documento") + "-" + TblCons100("DocumentoSerie") + " Reg " + TblCons100("Registro") + ",está com CstPis/Cofins nulo no produto " + TblCons175("Produto"), vbExclamation, "Atenção !!!"
                            End If
                            ApAliqPis = MVal(TblCons175("AliquotaPis"))
                            ApBasePis = TblCons175("PisBase")
                            ApPis = MVal(TblCons175("Pis"))
                            ApCstCofins = MNull(TblCons175("Situacao"))
                            ApAliqCofins = MVal(TblCons175("AliquotaCofins"))
                            ApBaseCofins = TblCons175("CofinsBase")
                            ApCofins = MVal(TblCons175("Cofins"))
                            ApBaseCred = MNull(TblCons175("CodBaseCred"))
                            ApRegFiscal = PFormat(TblCons100("Documento"), "######") + "-" + PFormat(TblCons100("DocumentoSerie"), "##")
                            ApNatRec = MNull(TblCons175("NatRec"))
                            If ApNatRec = "" Then
                                SQL = " SELECT FC_NatRec(" + MSqlStr(Left(TblCons100("Registro"), 2)) + "," + MSqlStr(TblCons175("Produto")) + "," + MSqlDat(TblCons100("DocumentoData")) + ")AS NatRec FROM DUAL"
                                Set TblConsNatRec = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsNatRec.EOF) Then
                                    ApNatRec = MNull(TblConsNatRec("NatRec"))
                                End If
                                Set TblConsNatRec = AbreTabela.SqlSELECT(SQL)
                                If ApNatRec = "" Then
                                    ApNatRec = "999"
                                    MsgBox "ApNatRec Nula Produto:" + TblCons175("Referencia") + " Nfce " + TblCons100("Documento") + "-" + TblCons100("DocumentoSerie") + " Reg " + TblCons100("Registro"), vbExclamation, "Atenção !!!"
                                End If
                            End If
                            ApOrigem = "C175"
                            ApValorTrib = TblCons175("PisBase")
                            If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                                ApCodCont = "01"
                            Else
                                ApCodCont = "51"
                            End If
                            If ApCstPis = "05" Then
                                ApCodCont = "31"
                            End If
                            ApTotal = TblCons175("ValorContabil")
                            ApSistema = TblCons100("Registro")
                            ApProduto = TblCons175("Referencia")
                            If Not (ApCstPis = "" Or ApCstCofins = "") Then
                                '*************************************************************************************************
                                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                                '*************************************************************************************************
                            End If
                        End If
                        '*********************************************************************************************************
                        TblCons175.MoveNext
                        '*********************************************************************************************************
                    Wend
                    If Apuracao = False Then
                        '*********************************************************************************************************
                        Print #1, "|";
                        Print #1, "C175"; "|";                                                                                                        '01-Tipo
                        Print #1, Trim(Mid(Ac, 1, 4)); "|";                                                                                           '02-Cfop
                        Print #1, Trim(PFormat(TotValorContabil, "9999999999#,##")); "|";                                                             '03-ValorTotal
                        If ProcDescIcms = False Then
                            Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";                                                         '04-ValorDesconto
                        Else
                            If ChkTributadoC111 = True And Mid(Ac, 5, 2) = "01" Then
                               'Print #1, Trim(PFormat(TotValorDesconto + TotIcms, "9999999999#,##")); "|";
                               'Print #1, Trim(PFormat(TotIcms, "9999999999#,##")); "|";
                                Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";
                            Else
                               'Print #1, Trim(PFormat(TotValorDesconto, "9999999999#,##")); "|";
                                Print #1, ; "|";
                            End If
                        End If
                        Print #1, Trim(Mid(Ac, 5, 2)); "|";                                                                                           '05-Situacao
                        Print #1, Trim(PFormat(TotPisBase, "9999999999#,##")); "|";                                                                   '06-PisBase
                        Print #1, Trim(PFormat(Mid(Ac, 7, 6), "99#,##")); "|";                                                                        '07-AliquotaPis
                        Print #1, "|";                                                                                                                '08-Base de Cálculo Pis (Em Quantidade)
                        Print #1, "|";                                                                                                                '09-Alíquota Do Pis (Em Reais)
                        Print #1, Trim(PFormat(TotPis, "9999999999#,##")); "|";                                                                       '10-Pis
                        Print #1, Trim(Mid(Ac, 5, 2)); "|";                                                                                           '11-Situacao
                        Print #1, Trim(PFormat(TotCofinsBase, "9999999999#,##")); "|";                                                                '12-CofinsBase
                        Print #1, Trim(PFormat(Mid(Ac, 13, 6), "99#,##")); "|";                                                                       '13-AliquotaCofins
                        Print #1, "|";                                                                                                                '14-Base de Cálculo Cofins (Em Quantidade)
                        Print #1, "|";                                                                                                                '15-Alíquota Do Cofins (Em Reais)
                        Print #1, Trim(PFormat(TotCofins, "9999999999#,##")); "|";                                                                    '16-Cofins
                        Print #1, ContaContabil; "|";                                                                                                 '17-Cta.Contabil
                        Print #1, "|"                                                                                                                 '18-InFormação Complementar
                        '*********************************************************************************************************
                        RC = RC + 1
                        RC175 = RC175 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    Set TblCons175 = Nothing
                End If
                '*****************************************************************************************************************
                TblCons100.MoveNext
            Wend
        End If
        Set TblCons100 = Nothing
    End If
End Sub
Private Sub Registro_C180()
            '********************************************************************************************************************
            If Apuracao = True Then Exit Sub
            '********************************************************************************************************************
            '************************************* REGISTRO C180 ****************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            If ChkGera(1).Value = 1 Then
                SQL = " SELECT      " + Chr(13)
                SQL = SQL + " I.Produto AS Produto," + Chr(13)
                SQL = SQL + " P.Dip AS NCM," + Chr(13)
                SQL = SQL + " SUM(I.Total) AS VrTotal" + Chr(13)
                SQL = SQL + " FROM  VendaPedido V," + Chr(13)
                SQL = SQL + " VendaPedidoItem I," + Chr(13)
                SQL = SQL + " CadProduto P" + Chr(13)
                SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'                If ChkTrib.Value = True Then
'                   SQL = SQL + " AND   V.IncidePisCofins IS NOT NULL" + Chr(13)
'                End If
                SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
                SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
                SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
                SQL = SQL + " GROUP BY I.Produto,P.Dip" + Chr(13)
                SQL = SQL + " ORDER BY I.Produto,P.Dip"
                '********************************************************************************************************************
                Termometro.Min = 0
                Termometro.Value = 0
                Termometro.Max = PSqlCount(SQL)
                DoEvents
                '********************************************************************************************************************
                Set TblCons180 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons180.EOF) Then
                    TblCons180.MoveFirst
                    While Not (TblCons180.EOF)
                        Me.Caption = "Processando : REGISTRO C180 "
                        LblMns.Caption = "REGISTRO C180-NFe Saídas": DoEvents
                        '************************************************************************************************************
                        Termometro.Value = Termometro.Value + 1
                        DoEvents
                        '************************************************************************************************************
                        Print #1, "|";
                        Print #1, "C180"; "|";                                                                                         '01-TIPO
                        Print #1, "55"; "|";                                                                                           '02-MODELO DA NOTA
                        Print #1, Replace(TxtDataInicio, "/", ""); "|";                                                                '03-INICIO
                        Print #1, Replace(TxtDataTermino, "/", ""); "|";                                                               '04-TERMINO
                        Print #1, MNull(Trim(TblCons180("Produto"))); "|";                                                             '05-PRODUTO
                        Print #1, MNull(Trim(TblCons180("NCM"))); "|";                                                                 '06-NCM
                        Print #1, "|";                                                                                                 '07-TIPI
                        Print #1, Trim(PFormat(TblCons180("VrTotal"), "9999999999#,##")); "|"                                          '08-VALORTOTAL
                        '************************************************************************************************************
                        '************************************* REGISTRO C181 ********************************************************
                        '************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C181 "
                        LblMns.Caption = "REGISTRO C181-NFe Saídas": DoEvents
                        '************************************************************************************************************
                        SQL = " SELECT      " + Chr(13)
                        SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                        SQL = SQL + " NVL(I.CstPis,'01') AS CstPis," + Chr(13)
                        SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS VrTotal," + Chr(13)
                        SQL = SQL + " SUM(I.PisBase) AS VrPisBase," + Chr(13)
                        SQL = SQL + " SUM(I.Pis) AS VrPis" + Chr(13)
                        SQL = SQL + " FROM  VendaPedido V," + Chr(13)
                        SQL = SQL + " VendaPedidoItem I," + Chr(13)
                        SQL = SQL + " LivCfop L" + Chr(13)
                        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                        SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                        SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                        SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'                        If ChkTrib.Value = True Then
'                           SQL = SQL + " AND   V.IncidePisCofins IS NOT NULL" + Chr(13)
'                        End If
                        SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                        SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
                        SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   I.Produto = " + MSqlStr(TblCons180("Produto")) + Chr(13)
                        SQL = SQL + " AND   I.PisBase > 0" + Chr(13)
                        SQL = SQL + " GROUP BY NVL(L.Conta,L.ContaContabil),NVL(I.CstPis,'01'),I.Cfop" + Chr(13)
                        SQL = SQL + " ORDER BY NVL(I.CstPis,'01'),I.Cfop" + Chr(13)
                        Set TblCons181 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons181.EOF) Then
                            TblCons181.MoveFirst
                            While Not (TblCons181.EOF)
                                '****************************************************************************************************
                                Print #1, "|";
                                Print #1, "C181"; "|";                                                                                 '01-TIPO
                                Print #1, MNull(Trim(TblCons181("CstPis"))); "|";                                                      '02-CSTPIS
                                Print #1, MNull(Trim(TblCons181("Cfop"))); "|";                                                        '03-CFOP
                                Print #1, Trim(PFormat(TblCons181("VrTotal"), "9999999999#,##")); "|";                                 '04-VRITEM
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                     '05-VRDESC
                                Print #1, Trim(PFormat(TblCons181("VrPisBase"), "9999999999#,##")); "|";                               '06-VRPISBASE
                                If TblCons181("VrPisBase") <> 0 Then
                                   Aliquota = TblCons181("VrPis") / TblCons181("VrPisBase") * 100
                                Else
                                   Aliquota = 0
                                End If
                                If Int(Aliquota) = 1 Then Aliquota = 1.65
                                Print #1, Trim(PFormat(Aliquota, "9999999999#,##")); "|";                                              '07-ALIQPIS
                                Print #1, "|";                                                                                         '08-QTD BASE PIS
                                Print #1, "|";                                                                                         '09-ALIQPIS EM REAIS
                                Print #1, Trim(PFormat(TblCons181("VrPis"), "9999999999#,##")); "|";                                   '10-VRPIS
                                Print #1, TblCons181("ContaContabil"); "|"                                                             '11-CTA.CONTABIL
                                TblCons181.MoveNext
                                RC = RC + 1
                                RC181 = RC181 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                             Wend
                        End If
                        '************************************************************************************************************
                        '************************************* REGISTRO C185 ********************************************************
                        '************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C185 "
                        LblMns.Caption = "REGISTRO C185-NFe Saídas": DoEvents
                        '************************************************************************************************************
                        SQL = " SELECT      " + Chr(13)
                        SQL = SQL + " NVL(I.CstCofins,'01') AS CstCofins," + Chr(13)
                        SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS VrTotal," + Chr(13)
                        SQL = SQL + " SUM(I.CofinsBase) AS VrCofinsBase," + Chr(13)
                        SQL = SQL + " SUM(I.Cofins) AS VrCofins" + Chr(13)
                        SQL = SQL + " FROM  VendaPedido V," + Chr(13)
                        SQL = SQL + " VendaPedidoItem I" + Chr(13)
                        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                        SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
                        SQL = SQL + " AND   V.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
'                        If ChkTrib.Value = True Then
'                           SQL = SQL + " AND   V.IncidePisCofins IS NOT NULL" + Chr(13)
'                        End If
                        SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                        SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
                        SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   I.Produto = " + MSqlStr(TblCons180("Produto")) + Chr(13)
                        SQL = SQL + " AND   I.CofinsBase > 0" + Chr(13)
                        SQL = SQL + " GROUP BY NVL(I.CstCofins,'01'),I.Cfop" + Chr(13)
                        SQL = SQL + " ORDER BY NVL(I.CstCofins,'01'),I.Cfop" + Chr(13)
                        Set TblCons185 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons185.EOF) Then
                            TblCons185.MoveFirst
                            While Not (TblCons185.EOF)
                                '****************************************************************************************************
                                Print #1, "|";
                                Print #1, "C185"; "|";                                                                                 '01-TIPO
                                Print #1, MNull(Trim(TblCons185("CstCofins"))); "|";                                                   '02-CSTCOFINS
                                Print #1, MNull(Trim(TblCons185("Cfop"))); "|";                                                        '03-CFOP
                                Print #1, Trim(PFormat(TblCons185("VrTotal"), "9999999999#,##")); "|";                                 '04-VRITEM
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                     '05-VRDESC
                                Print #1, Trim(PFormat(TblCons185("VrCofinsBase"), "9999999999#,##")); "|";                            '06-VRCOFINSBASE
                                If TblCons185("VrCofinsBase") <> 0 Then
                                   Aliquota = TblCons185("VrCofins") / TblCons185("VrCofinsBase") * 100
                                Else
                                   Aliquota = 0
                                End If
                                If Int(Aliquota) = 7 Then Aliquota = 7.6
                                Print #1, Trim(PFormat(Aliquota, "9999999999#,##")); "|";                                              '07-ALIQCOFINS
                                Print #1, "|";                                                                                         '08-QTD BASE Cofins
                                Print #1, "|";                                                                                         '09-ALIQCOFINS EM REAIS
                                Print #1, Trim(PFormat(TblCons185("VrCofins"), "9999999999#,##")); "|";                                '10-VRCOFINS
                                Print #1, "|"                                                                                          '11-CONTA CONTABIL
                                TblCons185.MoveNext
                                RC = RC + 1
                                RC185 = RC185 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                             Wend
                        End If
                        '************************************************************************************************************
                        TblCons180.MoveNext
                        '************************************************************************************************************
                        RC = RC + 1
                        RC180 = RC180 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    Wend
                    Set TblCons180 = Nothing
                End If
            End If
End Sub
Private Sub Registro_C190()
            '********************************************************************************************************************
            If Apuracao = True Then Exit Sub
            '********************************************************************************************************************
            '************************************* REGISTRO C190 ****************************************************************
            '********************************************************************************************************************
            If ChkGera(1).Value = 1 Then
                SQL = " SELECT      " + Chr(13)
                SQL = SQL + " I.Produto AS Produto," + Chr(13)
                SQL = SQL + " P.Dip AS NCM," + Chr(13)
                SQL = SQL + " SUM(I.Total) AS VrTotal" + Chr(13)
                SQL = SQL + " FROM  EstGems G," + Chr(13)
                SQL = SQL + " EstGemsItem I," + Chr(13)
                SQL = SQL + " CadProduto P" + Chr(13)
                SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                If ChkTrib.Value = True Then
                   SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                End If
                SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
                SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
                SQL = SQL + " GROUP BY I.Produto,P.Dip" + Chr(13)
                SQL = SQL + " ORDER BY I.Produto,P.Dip"
                '********************************************************************************************************************
                Termometro.Min = 0
                Termometro.Value = 0
                Termometro.Max = PSqlCount(SQL)
                DoEvents
                '********************************************************************************************************************
                Set TblCons190 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons190.EOF) Then
                    TblCons190.MoveFirst
                    While Not (TblCons190.EOF)
                        Me.Caption = "Processando : REGISTRO C190 "
                        LblMns.Caption = "REGISTRO C190-NFe Entradas": DoEvents
                        '************************************************************************************************************
                        Termometro.Value = Termometro.Value + 1
                        DoEvents
                        '************************************************************************************************************
                        Print #1, "|";
                        Print #1, "C190"; "|";                                                                                         '01-TIPO
                        Print #1, "55"; "|";                                                                                           '02-MODELO DA NOTA
                        Print #1, Replace(TxtDataInicio, "/", ""); "|";                                                                '03-INICIO
                        Print #1, Replace(TxtDataTermino, "/", ""); "|";                                                               '04-TERMINO
                        Print #1, MNull(Trim(TblCons190("Produto"))); "|";                                                             '05-PRODUTO
                        Print #1, MNull(Trim(TblCons190("NCM"))); "|";                                                                 '06-NCM
                        Print #1, "|";                                                                                                 '07-TIPI
                        Print #1, Trim(PFormat(TblCons190("VrTotal"), "9999999999#,##")); "|"                                          '08-VALORTOTAL
                        '************************************************************************************************************
                        '************************************* REGISTRO C191 ********************************************************
                        '************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C191 "
                        LblMns.Caption = "REGISTRO C191-NFe Entradas": DoEvents
                        '************************************************************************************************************
                        SQL = " SELECT      " + Chr(13)
                        SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                        SQL = SQL + " F.CnpjCpf AS CnpjCpf," + Chr(13)
                        SQL = SQL + " NVL(I.CstPis,'50') AS CstPis," + Chr(13)
                        SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS VrTotal," + Chr(13)
                        SQL = SQL + " SUM(I.PisBase) AS VrPisBase," + Chr(13)
                        SQL = SQL + " SUM(I.Pis) AS VrPis" + Chr(13)
                        SQL = SQL + " FROM  EstGems G," + Chr(13)
                        SQL = SQL + " EstGemsItem I," + Chr(13)
                        SQL = SQL + " CadFornecedor F ," + Chr(13)
                        SQL = SQL + " LivCfop L" + Chr(13)
                        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                        SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                        SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                        If ChkTrib.Value = True Then
                           SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                        End If
                        SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                        SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   I.Produto = " + MSqlStr(TblCons190("Produto")) + Chr(13)
                        SQL = SQL + " AND   I.Pisbase > 0" + Chr(13)
                        SQL = SQL + " GROUP BY F.CnpjCpf,NVL(I.CstPis,'50'),I.Cfop" + Chr(13)
                        SQL = SQL + " ORDER BY F.CnpjCpf,NVL(I.CstPis,'50'),I.Cfop" + Chr(13)
                        Set TblCons191 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons191.EOF) Then
                            TblCons191.MoveFirst
                            While Not (TblCons191.EOF)
                                '****************************************************************************************************
                                Print #1, "|";
                                Print #1, "C191"; "|";                                                                                 '01-TIPO
                                Print #1, MNull(Trim(Replace(Replace(Replace(TblCons191("CnpjCpf"), "/", ""), "-", ""), ".", ""))); "|"; '02-CNPJCPF
                                Print #1, MNull(Trim(TblCons191("CstPis"))); "|";                                                      '03-CSTPIS
                                Print #1, MNull(Trim(TblCons191("Cfop"))); "|";                                                        '04-CFOP
                                Print #1, Trim(PFormat(TblCons191("VrTotal"), "9999999999#,##")); "|";                                 '05-VRITEM
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                     '06-VRDESC
                                Print #1, Trim(PFormat(TblCons191("VrPisBase"), "9999999999#,##")); "|";                               '07-VRPISBASE
                                If TblCons191("VrPisBase") <> 0 Then
                                   Aliquota = TblCons191("VrPis") / TblCons191("VrPisBase") * 100
                                Else
                                   Aliquota = 0
                                End If
                                If Int(Aliquota) = 1 Then Aliquota = 1.65
                                Print #1, Trim(PFormat(Aliquota, "9999999999#,##")); "|";                                              '08-ALIQPIS
                                Print #1, "|";                                                                                         '09-QTD BASE PIS
                                Print #1, "|";                                                                                         '10-ALIQPIS EM REAIS
                                Print #1, Trim(PFormat(TblCons191("VrPis"), "9999999999#,##")); "|";                                   '11-VRPIS
                                Print #1, TblCons191("ContaContabil"); "|"                                                             '12-CTA.CONTABIL
                                TblCons191.MoveNext
                                RC = RC + 1
                                RC191 = RC191 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                             Wend
                        End If
                        '************************************************************************************************************
                        '************************************* REGISTRO C195 ********************************************************
                        '************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C195 "
                        LblMns.Caption = "REGISTRO C195-NFe Entradas": DoEvents
                        '************************************************************************************************************
                        SQL = " SELECT      " + Chr(13)
                        SQL = SQL + " F.CnpjCpf AS CnpjCpf," + Chr(13)
                        SQL = SQL + " NVL(I.CstCofins,'50') AS CstCofins," + Chr(13)
                        SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                        SQL = SQL + " SUM(I.Total) AS VrTotal," + Chr(13)
                        SQL = SQL + " SUM(I.CofinsBase) AS VrCofinsBase," + Chr(13)
                        SQL = SQL + " SUM(I.Cofins) AS VrCofins" + Chr(13)
                        SQL = SQL + " FROM  EstGems G," + Chr(13)
                        SQL = SQL + " EstGemsItem I," + Chr(13)
                        SQL = SQL + " CadFornecedor F " + Chr(13)
                        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                        SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                        If ChkTrib.Value = True Then
                           SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                        End If
                        SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                        SQL = SQL + " AND   G.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   I.Produto = " + MSqlStr(TblCons190("Produto")) + Chr(13)
                        SQL = SQL + " AND   I.CofinsBase > 0" + Chr(13)
                        SQL = SQL + " GROUP BY F.CnpjCpf,NVL(I.CstCofins,'50'),I.Cfop" + Chr(13)
                        SQL = SQL + " ORDER BY F.CnpjCpf,NVL(I.CstCofins,'50'),I.Cfop" + Chr(13)
                        Set TblCons195 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons195.EOF) Then
                            TblCons195.MoveFirst
                            While Not (TblCons195.EOF)
                                '****************************************************************************************************
                                Print #1, "|";
                                Print #1, "C195"; "|";                                                                                 '01-TIPO
                                Print #1, MNull(Trim(Replace(Replace(Replace(TblCons195("CnpjCpf"), "/", ""), "-", ""), ".", ""))); "|"; '02-CNPJCPF
                                Print #1, MNull(Trim(TblCons195("CstCofins"))); "|";                                                   '03-CSTCOFINS
                                Print #1, MNull(Trim(TblCons195("Cfop"))); "|";                                                        '04-CFOP
                                Print #1, Trim(PFormat(TblCons195("VrTotal"), "9999999999#,##")); "|";                                 '05-VRITEM
                                Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                     '06-VRDESC
                                Print #1, Trim(PFormat(TblCons195("VrCofinsBase"), "9999999999#,##")); "|";                            '07-VRCOFINSBASE
                                If TblCons195("VrCofinsBase") <> 0 Then
                                   Aliquota = TblCons195("VrCofins") / TblCons195("VrCofinsBase") * 100
                                Else
                                   Aliquota = 0
                                End If
                                If Int(Aliquota) = 7 Then Aliquota = 7.6
                                Print #1, Trim(PFormat(Aliquota, "9999999999#,##")); "|";                                              '08-ALIQCOFINS
                                Print #1, "|";                                                                                         '09-QTD BASE COFINS
                                Print #1, "|";                                                                                         '10-ALIQCOFINS EM REAIS
                                Print #1, Trim(PFormat(TblCons195("VrCofins"), "9999999999#,##")); "|";                                '11-VRCOFINS
                                Print #1, "|"                                                                                          '12-CONTA CONTABIL
                                TblCons195.MoveNext
                                RC = RC + 1
                                RC195 = RC195 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                             Wend
                        End If
                        '************************************************************************************************************
                        TblCons190.MoveNext
                        '************************************************************************************************************
                        RC = RC + 1
                        RC190 = RC190 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    Wend
                    Set TblCons190 = Nothing
                End If
            End If
End Sub
Private Sub Registro_C400()
    Dim Registro
    Dim Contador#
    Dim ContadorZ#
    Dim ContadorOrdem#
    Dim GtFinal#
    Dim VendaBruta#
    Dim Data
    '****************************************************************************************************************************
    '********************************************* REGISTRO C400 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando:REGISTRO C400 "
    LblMns.Caption = "REGISTRO C400-ECFs": DoEvents
    '****************************************************************************************************************************
    If ChkGera(2).Value = 1 Then
        SQL = " SELECT * FROM LivEcf" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Ecf    IN(SELECT Ecf FROM VendaEcf" + Chr(13)
        SQL = SQL + "                  WHERE  Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                  AND    GerencialOk IS NULL" + Chr(13)
        SQL = SQL + "                  AND    Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + ")" + Chr(13)
        SQL = SQL + " AND   NVL(Tipo,' ')NOT IN('59','65')" + Chr(13)
        SQL = SQL + " ORDER BY Ecf"
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        DoEvents
        '************************************************************************************************************************
        Set TblCons400 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons400.EOF) Then
            TblCons400.MoveFirst
            While Not (TblCons400.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                DoEvents
                '****************************************************************************************************************
                If Apuracao = False Then
                    Print #1, "|";
                    Print #1, "C400"; "|";                                                                                                            'Tipo
                    Print #1, "2D"; "|";                                                                                                              '2D Cupom Fiscal
                    Print #1, Trim(TblCons400("Modelo")); "|";                                                                                        'Modelo
                    Print #1, Trim(TblCons400("Serial")); "|";                                                                                        'Serial
                    Print #1, Trim(TblCons400("Ecf")); "|"                                                                                            'Ecf
                End If
                '****************************************************************************************************************
                '********************************* REGISTRO C405 ****************************************************************
                '****************************************************************************************************************
                SQL = " SELECT  * FROM VendaEcf" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + " AND   Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
                SQL = SQL + " AND ECF = " + MSqlStr(TblCons400("Ecf"))
                Set TblCons405 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons405.EOF) Then
                    TblCons405.MoveFirst
                    While Not (TblCons405.EOF)
                        '********************************************************************************************************
                        Me.Caption = "Processando:REGISTRO C405 "
                        LblMns.Caption = "REGISTRO C405-ECFs": DoEvents
                        '********************************************************************************************************
                        Registro = TblCons405("Registro")
                        Contador# = MVal(TblCons405("Contador"))
                        ContadorZ# = MVal(TblCons405("ContadorZ"))
                        ContadorOrdem# = MVal(TblCons405("ContadorOrdem"))
                        GtFinal# = MVal(TblCons405("GtFinal"))
                        VendaBruta# = MVal(TblCons405("VendaBruta"))
                        Data = TblCons405("Data")
                        '********************************************************************************************************
                        If Apuracao = False Then
                            Print #1, "|";
                            Print #1, "C405"; "|";                                                                                                    '01-Tipo
                            Print #1, Format(Data, "DDMMYYYY"); "|";                                                                                  '02-Data
                            Print #1, Trim(PFormat(Contador#, "9999999999999#")); "|";                                                                '03-Contador
                            Print #1, Trim(PFormat(ContadorZ#, "9999999999999#")); "|";                                                               '04-Contadorz
                            Print #1, Trim(PFormat(ContadorOrdem#, "9999999999999#")); "|";                                                           '05-Contadorordem
                            Print #1, Trim(PFormat(GtFinal#, "9999999999#,##")); "|";                                                                 '06-Gtfinal
                            Print #1, Trim(PFormat(VendaBruta#, "9999999999#,##")); "|"                                                               '07-Vendabruta
                            RC = RC + 1
                            RC405 = RC405 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '****************************************************************************************************
                            '********************* REGISTRO C481 ****************************************************************
                            '****************************************************************************************************
                            Me.Caption = "Processando:REGISTRO C481 "
                            LblMns.Caption = "REGISTRO C481-ECFs Cupom": DoEvents
                            '****************************************************************************************************
                            SQL = "SELECT" + Chr(13)
                            SQL = SQL + " NVL(L.Conta,L.ContaContabil)AS ContaContabil," + Chr(13)
                            SQL = SQL + " P.Codigo AS Produto," + Chr(13)
                            SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                            SQL = SQL + " I.CstPis AS Situacao," + Chr(13)
                            SQL = SQL + " V.Data AS Data," + Chr(13)
                            SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                            SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                            SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
                            SQL = SQL + " SUM(I.Total)AS Total," + Chr(13)
                            SQL = SQL + " SUM(I.PisBase)AS BasePis," + Chr(13)
                            SQL = SQL + " SUM(I.Pis)AS Pis," + Chr(13)
                            SQL = SQL + " SUM(I.Cofins)AS Cofins" + Chr(13)
                            SQL = SQL + " FROM VendaEcf V," + Chr(13)
                            SQL = SQL + " VendaEcfCupom E," + Chr(13)
                            SQL = SQL + " VendaEcfCupomItem I," + Chr(13)
                            SQL = SQL + " CadProduto P," + Chr(13)
                            SQL = SQL + " LivCfop L" + Chr(13)
                            SQL = SQL + " WHERE V.Data BETWEEN " + MSqlDat(TblCons405("Data")) + " AND " + MSqlDat(TblCons405("Data")) + Chr(13)
                            SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                            SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                            SQL = SQL + " AND   V.Registro = E.Registro" + Chr(13)
                            SQL = SQL + " AND   E.Cupom = I.Cupom" + Chr(13)
                            SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                            SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                            SQL = SQL + " AND   V.Registro = " + MSqlStr(Registro) + Chr(13)
                            SQL = SQL + " AND   V.Ecf = " + MSqlStr(TblCons400("Ecf")) + Chr(13)
                            SQL = SQL + " AND   V.GerencialOk IS NULL" + Chr(13)
                            SQL = SQL + " AND   E.SITUACAO = " + MSqlStr("00") + Chr(13)
                            SQL = SQL + " AND   I.Total > 0" + Chr(13)
                            SQL = SQL + " GROUP BY " + Chr(13)
                            SQL = SQL + " NVL(L.Conta,L.ContaContabil)," + Chr(13)
                            SQL = SQL + " P.Codigo," + Chr(13)
                            SQL = SQL + " P.Referencia," + Chr(13)
                            SQL = SQL + " I.CstPis," + Chr(13)
                            SQL = SQL + " V.Data," + Chr(13)
                            SQL = SQL + " I.AliquotaPis," + Chr(13)
                            SQL = SQL + " I.AliquotaCofins," + Chr(13)
                            SQL = SQL + " L.CodBaseCred" + Chr(13)
                            '****************************************************************************************************
                            Set TblCons481 = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCons481.EOF) Then
                                TblCons481.MoveFirst
                                While Not (TblCons481.EOF)
                                    '********************************************************************************************
                                    Print #1, "|";
                                    Print #1, "C481"; "|";                                                                                            '01-Tipo
                                    Print #1, TblCons481("Situacao"); "|";                                                                            '02-Situação Tributaria
                                    Print #1, Trim(PFormat(TblCons481("Total"), "9999999999#,##")); "|";                                              '03-Total
                                    Print #1, Trim(PFormat(TblCons481("BasePis"), "9999999999#,##")); "|";                                            '04-Base do Pis
                                    Print #1, Trim(PFormat(TblCons481("PisPer"), "9#,####")); "|";                                                    '05-Aliquota Pis
                                    Print #1, "|";                                                                                                    '06-Quantidade Base Pis
                                    Print #1, "|";                                                                                                    '07-Aliquota em Reais
                                    Print #1, Trim(PFormat(TblCons481("Pis"), "9999999999#,##")); "|";                                                '08-Valor do Pis
                                    Print #1, TblCons481("Referencia"); "|";                                                                          '09-Número do Documento
                                    Print #1, TblCons481("ContaContabil"); "|"                                                                        '10-Cta.Contabil
                                    '********************************************************************************************
                                    RC = RC + 1
                                    RC481 = RC481 + 1
                                    R9999 = R9999 + 1
                                    AnalisaLinha
                                    '********************************************************************************************
                                    TblCons481.MoveNext
                                Wend
                            End If
                            Set TblCons481 = Nothing
                        End If
                        '********************************************************************************************************
                        '************************* REGISTRO C485 ****************************************************************
                        '********************************************************************************************************
                        Me.Caption = "Processando:REGISTRO C485 "
                        LblMns.Caption = "REGISTRO C485-ECFs Cupom": DoEvents
                        '********************************************************************************************************
                        SQL = "SELECT      " + Chr(13)
                        SQL = SQL + " NVL(L.Conta,L.ContaContabil)AS ContaContabil," + Chr(13)
                        SQL = SQL + " P.Codigo AS Produto," + Chr(13)
                        SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
                        SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                        SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
                        SQL = SQL + " I.CstCofins AS Situacao," + Chr(13)
                        SQL = SQL + " V.Data AS Data," + Chr(13)
                        SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                        SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                        SQL = SQL + " SUM(I.Total)AS Total," + Chr(13)
                        SQL = SQL + " SUM(I.PisBase)AS BasePis," + Chr(13)
                        SQL = SQL + " SUM(I.CofinsBase)AS BaseCofins," + Chr(13)
                        SQL = SQL + " SUM(I.Pis)AS Pis," + Chr(13)
                        SQL = SQL + " SUM(I.Cofins)AS Cofins," + Chr(13)
                        SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
                        SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.Data)AS NatRec " + Chr(13)
                        SQL = SQL + " FROM VendaEcf V," + Chr(13)
                        SQL = SQL + " VendaEcfCupom E," + Chr(13)
                        SQL = SQL + " VendaEcfCupomItem I," + Chr(13)
                        SQL = SQL + " CadProduto P," + Chr(13)
                        SQL = SQL + " LivCfop L" + Chr(13)
                        SQL = SQL + " WHERE V.Data BETWEEN " + MSqlDat(TblCons405("Data")) + " AND " + MSqlDat(TblCons405("Data")) + Chr(13)
                        SQL = SQL + " AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                        SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
                        SQL = SQL + " AND   V.Registro = E.Registro" + Chr(13)
                        SQL = SQL + " AND   E.Cupom = I.Cupom" + Chr(13)
                        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
                        SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                        SQL = SQL + " AND   V.Registro = " + MSqlStr(Registro) + Chr(13)
                        SQL = SQL + " AND   V.Ecf = " + MSqlStr(TblCons400("Ecf")) + Chr(13)
                        SQL = SQL + " AND   E.SITUACAO = " + MSqlStr("00") + Chr(13)
                        SQL = SQL + " AND   I.Total > " + MSqlNum("0") + Chr(13)
                        SQL = SQL + " AND   V.GerencialOk IS NULL" + Chr(13)
                        SQL = SQL + " GROUP BY " + Chr(13)
                        SQL = SQL + " NVL(L.Conta,L.ContaContabil)," + Chr(13)
                        SQL = SQL + " P.Codigo," + Chr(13)
                        SQL = SQL + " P.Referencia," + Chr(13)
                        SQL = SQL + " I.Cfop," + Chr(13)
                        SQL = SQL + " I.CstPis," + Chr(13)
                        SQL = SQL + " I.CstCofins," + Chr(13)
                        SQL = SQL + " V.Data," + Chr(13)
                        SQL = SQL + " I.AliquotaPis," + Chr(13)
                        SQL = SQL + " I.AliquotaCofins," + Chr(13)
                        SQL = SQL + " L.CodBaseCred," + Chr(13)
                        SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.Data)" + Chr(13)
                        '********************************************************************************************************
                        Set TblCons485 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons485.EOF) Then
                            TblCons485.MoveFirst
                            While Not (TblCons485.EOF)
                                If Apuracao = False Then
                                    '********************************************************************************************
                                    Print #1, "|";
                                    Print #1, "C485"; "|";                                                                                            '01-Tipo
                                    Print #1, TblCons485("Situacao"); "|";                                                                            '02-Situação Tributaria
                                    Print #1, Trim(PFormat(TblCons485("Total"), "9999999999#,##")); "|";                                              '03-Total
                                    Print #1, Trim(PFormat(TblCons485("BaseCofins"), "9999999999#,##")); "|";                                         '04-Base do Cofins
                                    Print #1, Trim(PFormat(TblCons485("CofinsPer"), "9#,####")); "|";                                                 '05-Aliquota Cofins
                                    Print #1, "|";                                                                                                    '06-Quantidade Base Cofins
                                    Print #1, "|";                                                                                                    '07-Aliquota em Reais
                                    Print #1, Trim(PFormat(TblCons485("Cofins"), "9999999999#,##")); "|";                                             '08-Valor do Cofins
                                    Print #1, TblCons485("Referencia"); "|";                                                                          '09-Número do Documento
                                    Print #1, TblCons485("ContaContabil"); "|"                                                                        '10-Cta.Contabil
                                    '********************************************************************************************
                                    RC = RC + 1
                                    RC485 = RC485 + 1
                                    R9999 = R9999 + 1
                                    AnalisaLinha
                                    '********************************************************************************************
                                End If
                                If Apuracao = True Then
                                    ApEmpresa = EmpresaBase
                                    ApData = TblCons485("Data")
                                    ApCfop = MNull(TblCons485("Cfop"))
                                    ApCstPis = MNull(TblCons485("CstPis"))
                                    ApAliqPis = MVal(TblCons485("PisPer"))
                                    ApBasePis = TblCons485("BasePis")
                                    ApPis = MVal(TblCons485("Pis"))
                                    ApCstCofins = MNull(TblCons485("Situacao"))
                                    ApAliqCofins = MVal(TblCons485("CofinsPer"))
                                    ApBaseCofins = MVal(TblCons485("BaseCofins"))
                                    ApCofins = MVal(TblCons485("Cofins"))
                                    ApBaseCred = MNull(TblCons485("CodBaseCred"))
                                    ApRegFiscal = TblCons405("RegFiscal")
                                    ApNatRec = MNull(TblCons485("NatRec"))
                                    If ApNatRec = "" Then
                                        MsgBox "NatRec Nula Produto:" + TblCons485("Produto"), vbExclamation, "Atenção !!!"
                                    End If
                                    ApOrigem = "C485"
                                    ApValorTrib = TblCons485("Total")
                                    ApValorNaoTrib = TblCons485("Total") - TblCons485("Total")
                                    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                                        ApCodCont = "01"
                                    Else
                                        ApCodCont = "51"
                                    End If
                                    If ApCstPis = "05" Then
                                       ApCodCont = "31"
                                    End If
                                    ApTotal = TblCons485("Total")
                                    ApSistema = Registro
                                    ApProduto = TblCons485("Referencia")
                                    '********************************************************************************************
                                    Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                                    '********************************************************************************************
                                End If
                                '************************************************************************************************
                                TblCons485.MoveNext
                            Wend
                        End If
                        Set TblCons485 = Nothing
                        '********************************************************************************************************
                        '************************* REGISTRO C489 ****************************************************************
                        '********************************************************************************************************
                        Me.Caption = "Processando:REGISTRO C489"
                        LblMns.Caption = "REGISTRO C489-Processo Judicial": DoEvents
                        '********************************************************************************************************
                        If Apuracao = False Then
                            SQL = " SELECT * FROM LivSpedPisCofinsC111" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                            SQL = SQL + " AND   Inicio < = " + MSqlDat(TblCons405("Data")) + Chr(13)
                            SQL = SQL + " AND   Termino > = " + MSqlDat(TblCons405("Data")) + Chr(13)
                            Set TblCons489 = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCons489.EOF) Then
                                TblCons489.MoveFirst
                                While Not (TblCons489.EOF)
                                    Print #1, "|";
                                    Print #1, "C489"; "|";                                                                                            '01-Tipo
                                    Print #1, TblCons489("Processo"); "|";                                                                            '02-Processo
                                    Print #1, TblCons489("Origem"); "|"                                                                               '03-Origem
                                    '********************************************************************************************
                                    RC = RC + 1
                                    RC489 = RC489 + 1
                                    R9999 = R9999 + 1
                                    AnalisaLinha
                                    '********************************************************************************************
                                    TblCons489.MoveNext
                                Wend
                            End If
                            Set TblCons489 = Nothing
                        End If
                        '********************************************************************************************************
                        TblCons405.MoveNext
                    Wend
                    TblCons400.MoveNext
                    '************************************************************************************************************
                    If Apuracao = False Then
                        RC = RC + 1
                        RC400 = RC400 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                End If
            Wend
        End If
        Set TblCons405 = Nothing
        Set TblCons400 = Nothing
    End If
End Sub
Private Sub Registro_C500()
            '****************************************************************************************************************************
            '********************************************* REGISTRO C500 ****************************************************************
            '****************************************************************************************************************************
            If RegApur <> "2" Then Exit Sub
            '****************************************************************************************************************************
            SQL = ""
            SQL = SQL + " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " G.Registro AS Registro,"
            SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
            SQL = SQL + " G.DocumentoEmitente AS Emitente," + Chr(13)
            SQL = SQL + " G.DocumentoEspecie AS Especie," + Chr(13)
            SQL = SQL + " G.DocumentoSerie AS Serie," + Chr(13)
            SQL = SQL + " G.Documento AS Documento," + Chr(13)
            SQL = SQL + " G.RegFiscal AS RegFiscal," + Chr(13)
            SQL = SQL + " LPAD(NVL(G.SituacaoDocFiscal,' '),2,'0') AS SituacaoDocFiscal," + Chr(13)
            SQL = SQL + " G.DocumentoData AS Emissao," + Chr(13)
            SQL = SQL + " G.Data AS Entrada," + Chr(13)
            SQL = SQL + " G.ChaveNFe," + Chr(13)
            SQL = SQL + " G.ValorTotal AS ValorTotal," + Chr(13)
            SQL = SQL + " G.Desconto AS Desconto," + Chr(13)
            SQL = SQL + " G.ValorContabil AS ValorContabil," + Chr(13)
            SQL = SQL + " G.Icms AS Icms," + Chr(13)
            SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
            SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
            SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
            SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS PisBase," + Chr(13)
            SQL = SQL + " SUM(I.CofinsBase) AS CofinsBase," + Chr(13)
            SQL = SQL + " SUM(I.Pis) AS Pis," + Chr(13)
            SQL = SQL + " SUM(I.Cofins) AS Cofins," + Chr(13)
            SQL = SQL + " G.ObservacaoFiscal AS ObservacaoFiscal," + Chr(13)
            SQL = SQL + " E.EnergiaTipo AS EnergiaTipo," + Chr(13)
            SQL = SQL + " E.EnergiaClasse AS EnergiaClasse," + Chr(13)
            SQL = SQL + " E.EnergiaGrupo AS EnergiaGrupo," + Chr(13)
            SQL = SQL + " L.CodBaseCred AS CodBaseCred" + Chr(13)
            SQL = SQL + " FROM EstGems G," + Chr(13)
            SQL = SQL + " EstGemsItem I,"
            SQL = SQL + " LivCadEmpresa E," + Chr(13)
            SQL = SQL + " CadTipoMovimento T," + Chr(13)
            SQL = SQL + " LivCfop L," + Chr(13)
            SQL = SQL + " CobDocTipo C" + Chr(13)
            SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
               SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEspecie = C.Codigo" + Chr(13)
            If CDate(TxtDataInicio) >= "01/01/2020" Then
                SQL = SQL + " AND ((C.ModeloFiscal in ('06', '28', '29'))" + Chr(13)
                SQL = SQL + "  OR (SUBSTR(I.Cfop,2,3) in ('253', '653') AND C.ModeloFiscal in ('55', '66') AND G.ChaveNfe IS NOT NULL))" + Chr(13)
            Else
                SQL = SQL + " AND   T.EnergiaEletrica = " + MSqlStr("X") + Chr(13)
            End If
            SQL = SQL + " AND   NVL(I.PisBase,0) > 0" + Chr(13)
            SQL = SQL + " AND   NVL(I.CofinsBase,0) > 0" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " G.Registro," + Chr(13)
            SQL = SQL + " NVL(L.Conta,L.ContaContabil)," + Chr(13)
            SQL = SQL + " G.DocumentoEmitente," + Chr(13)
            SQL = SQL + " G.DocumentoEspecie," + Chr(13)
            SQL = SQL + " G.DocumentoSerie," + Chr(13)
            SQL = SQL + " G.Documento," + Chr(13)
            SQL = SQL + " G.RegFiscal," + Chr(13)
            SQL = SQL + " LPAD(NVL(G.SituacaoDocFiscal,' '),2,'0')," + Chr(13)
            SQL = SQL + " G.DocumentoData," + Chr(13)
            SQL = SQL + " G.Data," + Chr(13)
            SQL = SQL + " G.ChaveNFe," + Chr(13)
            SQL = SQL + " G.ValorTotal," + Chr(13)
            SQL = SQL + " G.Desconto," + Chr(13)
            SQL = SQL + " G.ValorContabil," + Chr(13)
            SQL = SQL + " G.Icms," + Chr(13)
            SQL = SQL + " I.AliquotaPis," + Chr(13)
            SQL = SQL + " I.AliquotaCofins," + Chr(13)
            SQL = SQL + " I.Cfop," + Chr(13)
            SQL = SQL + " I.CstPis," + Chr(13)
            SQL = SQL + " I.CstCofins," + Chr(13)
            SQL = SQL + " G.ObservacaoFiscal," + Chr(13)
            SQL = SQL + " E.EnergiaTipo," + Chr(13)
            SQL = SQL + " E.EnergiaClasse," + Chr(13)
            SQL = SQL + " E.EnergiaGrupo," + Chr(13)
            SQL = SQL + " L.CodBaseCred" + Chr(13)
            '****************************************************************************************************************************
            SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
            SQL = SQL + " WHERE V.Emitente = P.Codigo" + Chr(13)
            SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
            SQL = SQL + " ORDER BY V.Emissao,V.Registro"
            '****************************************************************************************************************************
            Set TblCons500 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons500.EOF) Then
                TblCons500.MoveFirst
                While Not (TblCons500.EOF)
                    '********************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO C500 "
                    LblMns.Caption = "REGISTRO C500-Energia Elétrica": DoEvents
                    If Apuracao = False Then
                        '********************************************************************************************************************
                        SQL = " SELECT ModeloFiscal" + Chr(13)
                        SQL = SQL + " FROM CobDocTipo" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons500("Especie"))
                        Set TblCons500Mod = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons500Mod.EOF) Then
                           CodMod = TblCons500Mod("ModeloFiscal")
                        Else
                           CodMod = "06"
                        End If
                        Set TblCons500Mod = Nothing
                        '********************************************************************************************************************
                        Print #1, "|";
                        Print #1, "C500"; "|";                                                                                               '01-TIPO
                        Print #1, Trim(TblCons500("Referencia")); "|";                                                                       '02-CÓDIGO DO PARTICIPANTE
                        Print #1, CodMod; "|";                                                                                               '03-MODELO DO DOCUMENTO FISCAL
                        Print #1, TblCons500("SituacaoDocFiscal"); "|";                                                                      '04-SITUAÇÃO DO DOCUMENTO FISCAL-00 REGULAR
                        Print #1, TblCons500("Serie"); "|";                                                                                  '05-SÉRIE
                        Print #1, "|";                                                                                                       '06-SUBSÉRIE
                        Print #1, PFormat(TblCons500("Documento"), "#########"); "|";                                                        '07-DOCUMENTO
                        Print #1, Format(TblCons500("Emissao"), "DDMMYYYY"); "|";                                                            '08-EMISSÃO
                        Print #1, Format(TblCons500("Entrada"), "DDMMYYYY"); "|";                                                            '09-ENTRADA
                        Print #1, Trim(PFormat(TblCons500("ValorTotal"), "9999999999#,##")); "|";                                            '10-TOTAL
                        Print #1, Trim(PFormat(TblCons500("Icms"), "9999999999#,##")); "|";                                                  '11-ICMS
                        'If MNull(TblCons500("ObservacaoFiscal")) = "" Then
                           Print #1, "|";                                                                                                    '12-COD.INFORMAÇÃO COMPLEMENTAR
                        'Else
                        '   Print #1, Right(TblCons500("Registro"), 6); "|";
                        'End If
                        Print #1, Trim(PFormat(TblCons500("Pis"), "9999999999#,##")); "|";                                                   '13-VLR.PIS
                        Print #1, Trim(PFormat(TblCons500("Cofins"), "9999999999#,##")); "|";                                                '14-VLR.COFINS
                        If CDate(TxtDataInicio) >= "01/01/2020" Then
                          If CodMod = "55" Or CodMod = "66" Then
                            Print #1, MNull(Trim(TblCons500("ChaveNFe"))); "|";                                                              '15-ChaveNFe
                          Else
                            Print #1, "|";
                          End If
                        End If
                        Print #1,
                        '****************************************************************************************************************************
                        RC = RC + 1
                        RC500 = RC500 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        '****************************************************************************************************************************
                        '********************************************* REGISTRO C501 ****************************************************************
                        '****************************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C501 "
                        LblMns.Caption = "C501-Energia Elétrica Analítico": DoEvents
                        '****************************************************************************************************************************
                        '****************************************************************************************************************************
                        '****************************************************************************************************************************
                        Print #1, "|";
                        Print #1, "C501"; "|";                                                                                               '01-TIPO
                        Print #1, TblCons500("CstPis"); "|";                                                                                 '02-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, Trim(PFormat(TblCons500("ValorTotal"), "9999999999#,##")); "|";                                            '03-VALOR
                        Print #1, TblCons500("CodBaseCred"); "|";                                                                            '04-CÓDIGO DA BASE DE CALCULO CONF.TABELA
                        Print #1, Trim(PFormat(TblCons500("PisBase"), "9999999999#,##")); "|";                                               '06-BASE DE CÁLCULO
                        Print #1, Trim(PFormat(TblCons500("PisPer"), "99#,##")); "|";                                                        '07-ALIQUOTA PIS
                        Print #1, Trim(PFormat(TblCons500("Pis"), "9999999999#,##")); "|";                                                   '08-VALOR PIS
                        Print #1, TblCons500("ContaContabil"); "|"                                                                           '09-CTA.CONTABIL
                        '****************************************************************************************************************************
                        RC = RC + 1
                        RC501 = RC501 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        Set TblCons501 = Nothing
                        '****************************************************************************************************************************
                        '********************************************* REGISTRO C505 ****************************************************************
                        '****************************************************************************************************************************
                        Me.Caption = "Processando : REGISTRO C505 "
                        LblMns.Caption = "C505-Energia Elétrica Analítico": DoEvents
                        '****************************************************************************************************************************
                        '****************************************************************************************************************************
                        '****************************************************************************************************************************
                        Print #1, "|";
                        Print #1, "C505"; "|";                                                                                               '01-TIPO
                        Print #1, TblCons500("CstCofins"); "|";                                                                              '02-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, Trim(PFormat(TblCons500("ValorTotal"), "9999999999#,##")); "|";                                            '03-VALOR
                        Print #1, TblCons500("CodBaseCred"); "|";                                                                            '04-CÓDIGO DA BASE DE CALCULO CONF.TABELA
                        Print #1, Trim(PFormat(TblCons500("CofinsBase"), "9999999999#,##")); "|";                                            '06-BASE DE CÁLCULO
                        Print #1, Trim(PFormat(TblCons500("CofinsPer"), "99#,##")); "|";                                                     '07-ALIQUOTA COFINS
                        Print #1, Trim(PFormat(TblCons500("Cofins"), "9999999999#,##")); "|";                                                '08-VALOR COFINS
                        Print #1, TblCons500("ContaContabil"); "|"                                                                           '09-CTA.CONTABIL
                        '****************************************************************************************************************************
                        RC = RC + 1
                        RC505 = RC505 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                   End If
                   If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblCons500("Entrada")
                        ApCfop = TblCons500("Cfop")
                        ApCstPis = TblCons500("CstPis")
                        ApAliqPis = MVal(TblCons500("PisPer"))
                        ApBasePis = TblCons500("PisBase")
                        ApPis = TblCons500("Pis")
                        ApCstCofins = TblCons500("CstCofins")
                        ApAliqCofins = MVal(TblCons500("CofinsPer"))
                        ApBaseCofins = TblCons500("CofinsBase")
                        ApCofins = TblCons500("Cofins")
                        ApBaseCred = MNull(TblCons500("CodBaseCred"))
                        ApRegFiscal = TblCons500("RegFiscal")
                        ApNatRec = ""
                        ApOrigem = "C505"
                        ApValorTrib = TblCons500("ValorTotal")
                        ApValorNaoTrib = TblCons500("ValorTotal") - TblCons500("ValorTotal")
                        ApCodCont = ""
                        ApTotal = TblCons500("ValorTotal")
                        ApSistema = TblCons500("Registro")
                        ApProduto = "000000"
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                    End If
                    Set TblCons505 = Nothing
                    '****************************************************************************************************************************
                     TblCons500.MoveNext
                Wend
            End If
            Set TblCons500 = Nothing
            '*************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Registro_C860_Sat()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C860 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C860 "
    LblMns.Caption = "REGISTRO C860-Sat": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  '59' AS Tipo," + Chr(13)
    SQL = SQL + "  VN.Serie AS Serie," + Chr(13)
    SQL = SQL + "  V.Empresa AS Empresa," + Chr(13)
    SQL = SQL + "  V.Data AS Data," + Chr(13)
    SQL = SQL + "  MIN(LPAD(VC.Cupom,9,'0')) AS Inicial," + Chr(13)
    SQL = SQL + "  MAX(LPAD(VC.Cupom,9,'0')) AS Final" + Chr(13)
    SQL = SQL + "  FROM VendaEcf V,VendaEcfCupom VC,VendaEcfCupomItem VN" + Chr(13)
    SQL = SQL + "  WHERE V.Registro = VC.Registro" + Chr(13)
    SQL = SQL + "  AND   V.Registro = VN.Registro" + Chr(13)
    SQL = SQL + "  AND   VC.Cupom = VN.Cupom" + Chr(13)
    SQL = SQL + "  AND   V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "  AND   V.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   V.GerencialOk IS NULL" + Chr(13)
    SQL = SQL + "  AND   (VC.Situacao = " + MSqlStr("00") + Chr(13)     'NORMAL
    'SQL = SQL + "         OR VC.Situacao = " + MSqlStr("02") + Chr(13)  'CANCELADOS
    'SQL = SQL + "         OR VC.Situacao = " + MSqlStr("05") + Chr(13)  'INUTILIZADA
    SQL = SQL + "        )" + Chr(13)
    SQL = SQL + "  AND   VN.Serie > '0'" + Chr(13)
    SQL = SQL + "  AND   V.ValorContabil > 0" + Chr(13)
    SQL = SQL + "  AND   SUBSTR(VN.Chave_Acesso,21,2) = '59'" + Chr(13)
    SQL = SQL + "  GROUP BY VN.Serie, V.Empresa,V.Data" + Chr(13)
    SQL = SQL + "  ORDER BY VN.Serie,V.Data"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    DoEvents
    '****************************************************************************************************************************
    Set TblCons860 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons860.EOF) Then
        TblCons860.MoveFirst
        While Not (TblCons860.EOF)
            Me.Caption = "Processando : REGISTRO C860 "
            LblMns.Caption = "REGISTRO C860-Sat": DoEvents
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "C860"; "|";                                                                                           '01-TIPO
                Print #1, "59"; "|";                                                                                             '02-MODELO FISCAL - SAT
                Print #1, TblCons860("Serie"); "|";                                                                              '03-SERIE
                Print #1, Format(TblCons860("Data"), "DDMMYYYY"); "|";                                                           '04-DATA
                Print #1, TblCons860("Inicial"); "|";                                                                            '05-NUMERO INICIAL
                Print #1, TblCons860("Final"); "|"                                                                               '06-NUMERO FINAL
            End If
            '********************************************************************************************************************
            RC = RC + 1
            RC860 = RC860 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            '************************************* REGISTRO C870 ****************************************************************
            '********************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C870 "
            LblMns.Caption = "REGISTRO C870-Sat": DoEvents
            '********************************************************************************************************************
            SQL = "SELECT" + Chr(13)
            SQL = SQL + " DISTINCT" + Chr(13)
            If Apuracao = True Then
                SQL = SQL + " V.Registro AS Registro," + Chr(13)
                SQL = SQL + " V.RegFiscal AS RegFiscal," + Chr(13)
            End If
            SQL = SQL + " P.Referencia AS Referencia," + Chr(13)
            SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
            SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.Data) AS NatRec," + Chr(13)
            SQL = SQL + " L.CodBaseCred AS CodBaseCred," + Chr(13)
            SQL = SQL + " I.CstPis AS Situacao," + Chr(13)
            SQL = SQL + " V.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms," + Chr(13)
            SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
            SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
            SQL = SQL + " SUM(I.Total) AS Total," + Chr(13)
            SQL = SQL + " SUM(I.PisBase) AS PisBase," + Chr(13)
            SQL = SQL + " ROUND(SUM(ROUND(I.PisBase * I.AliquotaPis / 100,4)),2) AS Pis," + Chr(13)
            SQL = SQL + " SUM(I.CofinsBase) AS CofinsBase," + Chr(13)
            SQL = SQL + " ROUND(SUM(ROUND(I.CofinsBase * I.AliquotaCofins / 100,4)),2) AS Cofins" + Chr(13)
            SQL = SQL + "             FROM VendaEcf V," + Chr(13)
            SQL = SQL + "             VendaEcfCupom E," + Chr(13)
            SQL = SQL + "             VendaEcfCupomItem I," + Chr(13)
            SQL = SQL + "             CadProduto P," + Chr(13)
            SQL = SQL + "             LivCfop L"
            SQL = SQL + "             WHERE V.Data BETWEEN " + MSqlDat(TblCons860("Data")) + " AND " + MSqlDat(TblCons860("Data")) + Chr(13)
            SQL = SQL + "             AND   V.Empresa  = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + "             AND   V.Registro = I.Registro" + Chr(13)
            SQL = SQL + "             AND   V.Registro = E.Registro" + Chr(13)
            SQL = SQL + "             AND   E.Cupom = I.Cupom" + Chr(13)
            SQL = SQL + "             AND   I.Produto = P.Codigo" + Chr(13)
            SQL = SQL + "             AND   I.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + "             AND   I.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + "             AND   SUBSTR(LPAD(REPLACE(I.Serie,'-',''),20,'0'),12,9)  = " + MSqlStr(TblCons860("Serie")) + Chr(13)
            SQL = SQL + "             AND   V.GerencialOk IS NULL" + Chr(13)
            SQL = SQL + "             AND   E.Situacao =  '00'" + Chr(13)
            SQL = SQL + "             AND   SUBSTR(I.Chave_Acesso,21,2) = '59'" + Chr(13)
            SQL = SQL + "             AND   I.Total > 0" + Chr(13)
            SQL = SQL + " GROUP BY " + Chr(13)
            If Apuracao = True Then
                SQL = SQL + " V.Registro," + Chr(13)
                SQL = SQL + " V.RegFiscal," + Chr(13)
            End If
            SQL = SQL + " P.Referencia," + Chr(13)
            SQL = SQL + " NVL(L.Conta,L.ContaContabil)," + Chr(13)
            SQL = SQL + " I.Cfop," + Chr(13)
            SQL = SQL + " I.CstPis," + Chr(13)
            SQL = SQL + " V.Data," + Chr(13)
            SQL = SQL + " I.AliquotaPis," + Chr(13)
            SQL = SQL + " I.AliquotaCofins," + Chr(13)
            SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.Data)," + Chr(13)
            SQL = SQL + " L.CodBaseCred"
            SQL = SQL + " ORDER BY " + Chr(13)
            If Apuracao = True Then
                SQL = SQL + " V.Registro," + Chr(13)
                SQL = SQL + " V.RegFiscal," + Chr(13)
            End If
            SQL = SQL + " P.Referencia," + Chr(13)
            SQL = SQL + " I.Cfop," + Chr(13)
            SQL = SQL + " I.CstPis," + Chr(13)
            SQL = SQL + " V.Data," + Chr(13)
            SQL = SQL + " I.AliquotaPis," + Chr(13)
            SQL = SQL + " I.AliquotaCofins," + Chr(13)
            SQL = SQL + " FC_NatRec(V.Empresa,I.Produto,V.Data)," + Chr(13)
            SQL = SQL + " L.CodBaseCred"
            '********************************************************************************************************************
            Set TblCons870 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons870.EOF) Then
                TblCons870.MoveFirst
                While Not (TblCons870.EOF)
                    If Apuracao = False Then
                        '********************************************************************************************************
                        If TblCons870("PisBase") <> TblCons870("Total") And TblCons870("PisBase") <> 0 And (TblCons870("Situacao") = "01") Then
                           ValorIcms = TblCons870("ValorIcms")
                        Else
                           ValorIcms = 0
                        End If
                        '*****************************************************************************************************
                        Print #1, "|";
                        Print #1, "C870"; "|";                                                                                               '01-TIPO
                        Print #1, TblCons870("Referencia"); "|";                                                                             '02-PRODUTO
                        Print #1, TblCons870("Cfop"); "|";                                                                                   '03-CFOP
                        Print #1, Trim(PFormat(TblCons870("Total"), "9999999999#,##")); "|";                                                 '04-TOTAL
                       'Print #1, Trim(PFormat(0 + ValorIcms, "9999999999#,##")); "|";                                                       '05-DESCONTO
                       'PROCESSO 259018 ' AQUIO
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                   '05-DESCONTO
                        Print #1, TblCons870("Situacao"); "|";                                                                               '06-SITUAÇÃO TRIBUTARIA PIS
                        Print #1, Trim(PFormat(TblCons870("PisBase"), "9999999999#,##")); "|";                                               '07-BASE DO PIS
                        Print #1, Trim(PFormat(TblCons870("PisPer"), "9#,####")); "|";                                                       '08-ALIQUOTA PIS
                        Print #1, Trim(PFormat(TblCons870("Pis"), "9999999999#,##")); "|";                                                   '09-VALOR DO PIS
                        Print #1, TblCons870("Situacao"); "|";                                                                               '10-SITUAÇÃO TRIBUTARIA COFINS
                        Print #1, Trim(PFormat(TblCons870("CofinsBase"), "9999999999#,##")); "|";                                            '11-BASE DO COFINS
                        Print #1, Trim(PFormat(TblCons870("CofinsPer"), "9#,####")); "|";                                                    '12-ALIQUOTA COFINS
                        Print #1, Trim(PFormat(TblCons870("Cofins"), "9999999999#,##")); "|";                                                '13-VALOR DO COFINS
                        Print #1, TblCons870("ContaContabil"); "|"                                                                           '14-CTA.CONTABIL
                        '********************************************************************************************************
                    End If
                    If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblCons870("Data")
                        ApCstPis = MNull(TblCons870("Situacao"))
                        ApAliqPis = MVal(TblCons870("PisPer"))
                        ApBasePis = TblCons870("PisBase")
                        ApCfop = MVal(TblCons870("Cfop"))
                        ApPis = MVal(TblCons870("Pis"))
                        ApCstCofins = MNull(TblCons870("Situacao"))
                        ApAliqCofins = MVal(TblCons870("CofinsPer"))
                        ApBaseCofins = MVal(TblCons870("CofinsBase"))
                        ApCofins = MVal(TblCons870("Cofins"))
                        ApBaseCred = MNull(TblCons870("CodBaseCred"))
                        ApRegFiscal = TblCons870("RegFiscal")
                        ApNatRec = MNull(TblCons870("NatRec"))
                        If ApNatRec = "" Then
                            MsgBox "NatRec Nula Produto : " + TblCons870("Referencia"), vbExclamation, "Atenção !!!"
                        End If
                        ApOrigem = "C870"
                        ApValorTrib = TblCons870("Total")
                        ApValorNaoTrib = TblCons870("Total") - TblCons870("Total")
                        If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                            ApCodCont = "01"
                        Else
                            ApCodCont = "51"
                        End If
                        If ApCstPis = "05" Then
                           ApCodCont = "31"
                        End If
                        ApTotal = TblCons870("Total")
                        ApSistema = TblCons870("Registro")
                        ApProduto = TblCons870("Referencia")
                        '********************************************************************************************************
                        Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                        '********************************************************************************************************
                    End If
                    RC = RC + 1
                    RC870 = RC870 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    TblCons870.MoveNext
                Wend
            End If
            Set TblCons870 = Nothing
            '********************************************************************************************************************
            '************************************* REGISTRO C890 ****************************************************************
            '********************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C890"
            LblMns.Caption = "REGISTRO C890-Processo Judicial": DoEvents
            '********************************************************************************************************************
            If Apuracao = False Then
                SQL = " SELECT * FROM LivSpedPisCofinsC111" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons860("Empresa")) + Chr(13)
                SQL = SQL + " AND   Inicio < = " + MSqlDat(TblCons860("Data")) + Chr(13)
                SQL = SQL + " AND   Termino > = " + MSqlDat(TblCons860("Data")) + Chr(13)
                Set TblCons890 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons890.EOF) Then
                    TblCons890.MoveFirst
                    While Not (TblCons890.EOF)
                        Print #1, "|";
                        Print #1, "C890"; "|";                                                                                         '01-TIPO
                        Print #1, TblCons890("Processo"); "|";                                                                         '02-PROCESSO
                        Print #1, TblCons890("Origem"); "|"                                                                            '03-ORIGEM
                        '*********************************************************************************************************
                        RC = RC + 1
                        RC890 = RC890 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                        '*********************************************************************************************************
                        TblCons890.MoveNext
                    Wend
                End If
                Set TblCons890 = Nothing
            End If
            '********************************************************************************************************************
            TblCons860.MoveNext
        Wend
    End If
    Set TblCons860 = Nothing
End Sub
Private Sub Registro_C990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RC); "|"                                                                                                      '02-QUANTIDADE BLOCO C
    '****************************************************************************************************************************
    RC990 = RC990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_D001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO D001 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    If RegApur <> "2" Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  (SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM EstGems" + Chr(13)
    SQL = SQL + "        WHERE TipoMovimento IN (SELECT       Codigo" + Chr(13)
    SQL = SQL + "                                FROM  CadTipoMovimento" + Chr(13)
    SQL = SQL + "                                WHERE (Transporte = " + MSqlStr("X") + " OR Telecomunicacao = " + MSqlStr("X") + ")" + Chr(13)
    SQL = SQL + "                               )"
    SQL = SQL + "        AND   Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   TipoMovimento IN (SELECT       Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + "         AND   IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM LivCte" + Chr(13)
    SQL = SQL + "        WHERE Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "        AND    Situacao <> '05'" + Chr(13)
    SQL = SQL + "       ) A"
    '****************************************************************************************************************************
    Set TblConsD001 = AbreTabela.SqlSELECT(SQL)
    If TblConsD001(0) = 0 Then
        Print #1, "|";
        Print #1, "D001"; "|";                                                                                                   '01-TIPO
        Print #1, "1"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    Else
        Print #1, "|";
        Print #1, "D001"; "|";                                                                                                   '01-TIPO
        Print #1, "0"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    End If
    Set TblConsD001 = Nothing
    '****************************************************************************************************************************
    RD = RD + 1
    RD001 = RD001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_D010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO D010 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    If RegApur <> "2" Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  (SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM EstGems" + Chr(13)
    SQL = SQL + "        WHERE TipoMovimento IN (SELECT       Codigo" + Chr(13)
    SQL = SQL + "                                FROM  CadTipoMovimento" + Chr(13)
    SQL = SQL + "                                WHERE (Transporte = " + MSqlStr("X") + " OR Telecomunicacao = " + MSqlStr("X") + ")" + Chr(13)
    SQL = SQL + "                               )"
    SQL = SQL + "        AND   Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   TipoMovimento IN (SELECT       Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + "         AND   IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + "        AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM LivCte" + Chr(13)
    SQL = SQL + "        WHERE Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "        AND   Situacao <> '05'" + Chr(13)
    SQL = SQL + "       ) A"
    '****************************************************************************************************************************
    Set TblConsD001 = AbreTabela.SqlSELECT(SQL)
    If TblConsD001(0) <> 0 Then
        Print #1, "|";
        Print #1, "D010"; "|";                                                                                                       '01-TIPO
        Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|"                                                           '02-CNPJCPF
        RD = RD + 1
        RD010 = RD010 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
End Sub
Private Sub Registro_D100()
    '****************************************************************************************************************************
    '************************************* REGISTRO D100 ************************************************************************
    '****************************************************************************************************************************
    If RegApur <> "2" Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT CnpjCpf" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "        SELECT F.CnpjCpf AS CnpjCpf" + Chr(13)
    SQL = SQL + "        FROM EstGems G,CadFornecedor F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "        WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + "        AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + "        AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + "        AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + "        AND   T.Transporte = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "        AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "        AND   (G.DocumentoEspecie IN ('CT', 'CE') OR SUBSTR(G.ChaveCte,21,2) IN ('57', '67'))" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY CnpjCpf" + Chr(13)
    SQL = SQL + " ORDER BY CnpjCpf"
    '****************************************************************************************************************************
    Set TblConsFornecedor = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFornecedor.EOF) Then
        While Not (TblConsFornecedor.EOF)
            SQL = " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "         SELECT" + Chr(13)
            SQL = SQL + "         G.Registro," + Chr(13)
            SQL = SQL + "         G.RegFiscal," + Chr(13)
            SQL = SQL + "         G.DocumentoEmitente," + Chr(13)
            SQL = SQL + "         G.DocumentoEspecie," + Chr(13)
            SQL = SQL + "         G.ChaveCte," + Chr(13)
            SQL = SQL + "         G.DocumentoSerie," + Chr(13)
            SQL = SQL + "         G.Documento," + Chr(13)
            SQL = SQL + "         G.Data," + Chr(13)
            SQL = SQL + "         G.DocumentoData," + Chr(13)
            SQL = SQL + "         G.ValorContabil," + Chr(13)
            SQL = SQL + "         G.Desconto," + Chr(13)
            SQL = SQL + "         G.BaseIcms," + Chr(13)
            SQL = SQL + "         G.Icms," + Chr(13)
            SQL = SQL + "         NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
            SQL = SQL + "         NVL(L.CodBaseCred,'03') AS CodBaseCred" + Chr(13)
            SQL = SQL + "         FROM EstGems G,CadFornecedor F,CadTipoMovimento T,LivCfop L" + Chr(13)
            SQL = SQL + "         WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + "         AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
               SQL = SQL + "         AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + "         AND   G.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + "         AND   G.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + "         AND   T.Transporte = " + MSqlStr("X") + Chr(13)
            SQL = SQL + "         AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + "         AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + "         AND   ((G.DocumentoEspecie IN ('CT', 'CE') OR SUBSTR(G.ChaveCte,21,2) IN ('57', '67'))" + Chr(13)
            SQL = SQL + "         AND   F.CnpjCpf = " + MSqlStr(TblConsFornecedor("CnpjCpf")) + Chr(13)
            '****************************************************************************************************************************
            SQL = SQL + "      )) V,CodPessoas P" + Chr(13)
            SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
            SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
            '********************************************************************************************************************
            Set TblConsD100 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsD100.EOF) Then
                '********************************************************************************************************************
                Me.Caption = "Processando : REGISTRO D100"
                LblMns.Caption = "D100-Transporte": DoEvents
                '********************************************************************************************************************
                TblConsD100.MoveFirst
                While Not (TblConsD100.EOF)
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D100"; "|";                                                                                                '01-TIPO
                        Print #1, "0"; "|";                                                                                                   '02-INDICADOR DO TIPO DE OPERAÇÃO:0-AQUISIÇÃO/1-PRESTAÇÃO
                        Print #1, "1"; "|";                                                                                                   '03-INDICADOR DO EMITENTE DO DOCUMENTO FISCAL:0-EMISSÃO PRÓPRIA/1-TERCEIROS
                        Print #1, Trim(TblConsD100("Referencia")); "|";
                        If MNull(TblConsD100("ChaveCte")) <> "" Then
                            Print #1, Mid(TblConsD100("ChaveCte"), 21, 2); "|";                                                               '05-MODELO DO DOCUMENTO
                        Else
                            Print #1, "08"; "|";
                        End If
                        Print #1, "00"; "|";                                                                                                  '06-SITUAÇÃO/00-DOCUMENTO REGULAR
                        Print #1, MNull(TblConsD100("DocumentoSerie")); "|";                                                                  '07-SÉRIE DO DOCUMENTO
                        Print #1, "|";                                                                                                        '08-SUBSÉRIE
                        Print #1, PFormat(TblConsD100("Documento"), "#########"); "|";                                                        '09-DOCUMENTO
                        If MNull(TblConsD100("ChaveCte")) <> "" Then
                            Print #1, MNull(TblConsD100("ChaveCte")); "|";                                                                    '10-CHAVE DO CONHECIMENTO DE TRANSPORTE ELETRÔNICO
                        Else
                            Print #1, "|";                                                                                                    '10-CHAVE DO CONHECIMENTO DE TRANSPORTE ELETRÔNICO
                        End If
                        Print #1, Format(TblConsD100("DocumentoData"), "DDMMYYYY"); "|";                                                      '11-EMISSÃO
                        Print #1, Format(TblConsD100("Data"), "DDMMYYYY"); "|";                                                               '12-AQUISIÇÃO
                        Print #1, "|";                                                                                                        '13-TIPO DE CONHECIMENTO
                        Print #1, "|";                                                                                                        '14-CHAVE DO CT-E
                        Print #1, Trim(PFormat(TblConsD100("ValorContabil"), "9999999999#,##")); "|";                                         '15-TOTAL
                        Print #1, Trim(PFormat(TblConsD100("Desconto"), "9999999999#,##")); "|";                                              '16-DESCONTO
                        Print #1, "1"; "|";                                                                                                   '17-TIPO DO FRETE:0-POR CONTA DE TERCEIROS/1-POR CONTA DO EMITENTE/2-POR CONTA DO DESTINATÁRIO/9-SEM COBRANÇA DE FRETE.
                        Print #1, Trim(PFormat(TblConsD100("ValorContabil"), "9999999999#,##")); "|";                                         '18-TOTAL
                        Print #1, Trim(PFormat(TblConsD100("BaseIcms"), "9999999999#,##")); "|";                                              '19-BASE DE CÁLCULO DO ICMS
                        Print #1, Trim(PFormat(TblConsD100("Icms"), "9999999999#,##")); "|";                                                  '20-VALOR DO ICMS
                        Print #1, "0,00"; "|";                                                                                                '21-NÃO-TRIBUTADO
                        Print #1, "|";                                                                                                        '22-INFORMAÇÃO COMPLEMENTAR
                        Print #1, TblConsD100("ContaContabil"); "|"                                                                           '23-CTA.CONTABIL
                        RD = RD + 1
                        RD100 = RD100 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO D101 ****************************************************************
                    '************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO D101 "
                    LblMns.Caption = "D101-Transporte": DoEvents
                    '************************************************************************************************************
                    SQL = "SELECT      " + Chr(13)
                    SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                    SQL = SQL + " G.ValorContabil AS ValorTotal," + Chr(13)
                    SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                    SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
                    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
                    SQL = SQL + " I.Pis AS Pis," + Chr(13)
                    SQL = SQL + " I.Cofins AS Cofins" + Chr(13)
                    SQL = SQL + " FROM EstGems G," + Chr(13)
                    SQL = SQL + "      EstGemsItem I," + Chr(13)
                    SQL = SQL + "      CadTipoMovimento T," + Chr(13)
                    SQL = SQL + "      LivCfop L" + Chr(13)
                    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
                    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   G.Registro = " + MSqlStr(TblConsD100("Registro")) + Chr(13)
                    '************************************************************************************************************
                    Set TblConsD101 = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D101"; "|";                                                                                               '01-TIPO
                        Print #1, "2"; "|";                                                                                                  '02-INDICADOR DA NATUREZA DO FRETE
                        Print #1, Trim(PFormat(TblConsD101("ValorTotal"), "9999999999#,##")); "|";                                           '03-VALOR
                        Print #1, TblConsD101("CstPis"); "|";                                                                                '04-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, TblConsD100("CodBaseCred"); "|";                                                                           '05-CÓDIGO DA BASE DE CRÉDITO = 01-AQUISIÇÃO BENS PRA REVENDA
                        Print #1, Trim(PFormat(TblConsD101("PisBase"), "9999999999#,##")); "|";                                              '06-VALOR BASE
                        Print #1, Trim(PFormat(TblConsD101("PisPer"), "99#,##")); "|";                                                       '07-ALÍQUOTA PIS
                        Print #1, Trim(PFormat(TblConsD101("Pis"), "9999999999#,##")); "|";                                                  '08-VALOR DO PIS
                        Print #1, TblConsD101("ContaContabil"); "|"                                                                          '09-CTA.CONTABIL
                        '************************************************************************************************************
                        RD = RD + 1
                        RD101 = RD101 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO D105 ****************************************************************
                    '************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO D105 "
                    LblMns.Caption = "D105-Transporte": DoEvents
                    '************************************************************************************************************
                    SQL = "SELECT      " + Chr(13)
                    SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                    SQL = SQL + " G.ValorContabil AS ValorTotal," + Chr(13)
                    SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                    SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                    SQL = SQL + " '' AS CodCont," + Chr(13)
                    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
                    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
                    SQL = SQL + " I.Pis AS Pis," + Chr(13)
                    SQL = SQL + " I.Cofins AS Cofins" + Chr(13)
                    SQL = SQL + " FROM EstGems G," + Chr(13)
                    SQL = SQL + "      EstGemsItem I," + Chr(13)
                    SQL = SQL + "      CadTipoMovimento T," + Chr(13)
                    SQL = SQL + "      LivCfop L" + Chr(13)
                    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
                    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   G.Registro = " + MSqlStr(TblConsD100("Registro")) + Chr(13)
                    '************************************************************************************************************
                    Set TblConsD105 = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D105"; "|";                                                                                               '01-TIPO
                        Print #1, "2"; "|";                                                                                                  '02-INDICADOR DA NATUREZA DO FRETE
                        Print #1, Trim(PFormat(TblConsD105("ValorTotal"), "9999999999#,##")); "|";                                           '03-VALOR
                        Print #1, TblConsD101("CstCofins"); "|";                                                                             '04-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, TblConsD100("CodBaseCred"); "|";                                                                           '05-CÓDIGO DA BASE DE CRÉDITO = 01-AQUISIÇÃO BENS PRA REVENDA
                        Print #1, Trim(PFormat(TblConsD105("CofinsBase"), "9999999999#,##")); "|";                                           '06-VALOR BASE
                        Print #1, Trim(PFormat(TblConsD105("CofinsPer"), "99#,##")); "|";                                                    '07-ALÍQUOTA COFINS
                        Print #1, Trim(PFormat(TblConsD105("Cofins"), "9999999999#,##")); "|";                                               '08-VALOR DO COFINS
                        Print #1, TblConsD105("ContaContabil"); "|"                                                                          '09-CTA.CONTABIL
                        '************************************************************************************************************
                        RD = RD + 1
                        RD105 = RD105 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblConsD100("Data")
                        ApCfop = TblConsD101("Cfop")
                        ApCstPis = TblConsD101("CstPis")
                        ApAliqPis = MVal(TblConsD101("PisPer"))
                        ApBasePis = TblConsD101("PisBase")
                        ApPis = TblConsD101("Pis")
                        ApCstCofins = TblConsD101("CstCofins")
                        ApAliqCofins = MVal(TblConsD105("CofinsPer"))
                        ApBaseCofins = TblConsD105("CofinsBase")
                        ApCofins = TblConsD105("Cofins")
                        ApBaseCred = MNull(TblConsD100("CodBaseCred"))
                        ApRegFiscal = TblConsD100("RegFiscal")
                        ApNatRec = ""
                        ApOrigem = "D105"
                        ApValorTrib = TblConsD100("ValorContabil")
                        ApValorNaoTrib = TblConsD100("ValorContabil") - TblConsD100("ValorContabil")
                        ApCodCont = MNull(TblConsD105("CodCont"))
                        ApTotal = TblConsD100("ValorContabil")
                        ApSistema = TblConsD100("Registro")
                        ApProduto = "000000"
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                    End If
                    Set TblConsD101 = Nothing
                    Set TblConsD105 = Nothing
                    '************************************************************************************************************
                    TblConsD100.MoveNext
                    '************************************************************************************************************
                Wend
            End If
            Set TblConsD100 = Nothing
            '********************************************************************************************************************
            TblConsFornecedor.MoveNext
        Wend
    End If
    Set TblConsFornecedor = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_D200()
    '*****************************************************************************************************************************
    Dim AcDocumentoData                                                             As String
    Dim AcDocMin                                                                    As String
    Dim AcDocMax                                                                    As String
    Dim AcTotal                                                                     As Double
    Dim AcDesconto                                                                  As Double
    Dim AcDocumentoEspecie                                                          As String
    Dim AcDocumentoSerie                                                            As String
    Dim AcChaveCte                                                                  As String
    Dim AcCfop                                                                      As String
    '*****************************************************************************************************************************
    Dim AcContaContabil                                                             As String
    Dim AcValorTotal                                                                As Double
    Dim AcPisPer                                                                    As Single
    Dim AcCofinsPer                                                                 As Single
    Dim AcPisBase                                                                   As Double
    Dim AcCofinsBase                                                                As Double
    Dim AcCstPis                                                                    As String
    Dim AcCstCofins                                                                 As String
    Dim AcPis                                                                       As Double
    Dim AcCofins                                                                    As Double
    '*****************************************************************************************************************************
    '********************************************* REGISTRO D200 *****************************************************************
    '*****************************************************************************************************************************
    If RegApur <> "2" Then Exit Sub
    '*****************************************************************************************************************************
    SQL = " SELECT P.Pessoas AS Referencia, V.*" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + "         'CTE'||L.Registro AS Registro," + Chr(13)
    SQL = SQL + "         L.Registro AS RegFiscal," + Chr(13)
    SQL = SQL + "         L.Participante AS DocumentoEmitente," + Chr(13)
    SQL = SQL + "         'CE' AS DocumentoEspecie," + Chr(13)
    SQL = SQL + "         L.Chave  AS ChaveCte," + Chr(13)
    SQL = SQL + "         LPAD (L.Serie,3,'0')  AS DocumentoSerie," + Chr(13)
    SQL = SQL + "         L.Documento," + Chr(13)
    SQL = SQL + "         L.Cfop," + Chr(13)
    SQL = SQL + "         L.Aquisicao AS Data," + Chr(13)
    SQL = SQL + "         L.Emissao AS DocumentoData," + Chr(13)
    SQL = SQL + "         L.Total AS ValorContabil," + Chr(13)
    SQL = SQL + "         NVL (L.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + "         L.BaseIcms," + Chr(13)
    SQL = SQL + "         L.ValorIcms AS Icms," + Chr(13)
    SQL = SQL + "         NVL(I.Conta,I.ContaContabil) AS ContaContabil," + Chr(13)
    SQL = SQL + "         I.CodBaseCred AS CodBaseCred" + Chr(13)
    SQL = SQL + " FROM   LivCte L," + Chr(13)
    SQL = SQL + "        CadFornecedor V," + Chr(13)
    SQL = SQL + "        LivCfop I" + Chr(13)
    SQL = SQL + " WHERE  L.Participante = V.Codigo" + Chr(13)
    SQL = SQL + " AND    L.Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND    L.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND    L.Cfop = I.Codigo" + Chr(13)
    SQL = SQL + " AND    L.Situacao NOT IN ('02','05')" + Chr(13)
    SQL = SQL + "        ) V," + Chr(13)
    SQL = SQL + " CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
    SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
    SQL = SQL + " ORDER BY V.DocumentoData,V.Documento,V.Cfop" + Chr(13)
    '*****************************************************************************************************************************
    Set TblConsD200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsD200.EOF) Then
        '*************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO D200"
        LblMns.Caption = "D200-Transporte": DoEvents
        '*************************************************************************************************************************
        TblConsD200.MoveFirst
        '*************************************************************************************************************************
        AcChave = Format(TblConsD200("DocumentoData"), "DD/MM/YYYY") + TblConsD200("Cfop")
        AcDocumentoData = Format(TblConsD200("DocumentoData"), "DD/MM/YYYY")
        AcDocMin = TblConsD200("Documento")
        AcDocMax = TblConsD200("Documento")
        AcTotal = 0
        AcDesconto = 0
        AcDocumentoEspecie = TblConsD200("DocumentoEspecie")
        AcDocumentoSerie = TblConsD200("DocumentoSerie")
        AcChaveCte = TblConsD200("ChaveCte")
        AcCfop = TblConsD200("Cfop")
        '*************************************************************************************************************************
        AcContaContabil = ""
        AcValorTotal = 0
        AcPisPer = 0
        AcCofinsPer = 0
        AcPisBase = 0
        AcCofinsBase = 0
        AcCstPis = "00"
        AcCstCofins = "00"
        AcPis = 0
        AcCofins = 0
        '*************************************************************************************************************************
        While Not (TblConsD200.EOF)
            If AcChave <> Format(TblConsD200("DocumentoData"), "DD/MM/YYYY") + TblConsD200("Cfop") Then
                '*****************************************************************************************************************
                GoSub GerarTxt
                '*****************************************************************************************************************
                AcChave = Format(TblConsD200("DocumentoData"), "DD/MM/YYYY") + TblConsD200("Cfop")
                AcDocumentoData = Format(TblConsD200("DocumentoData"), "DD/MM/YYYY")
                AcDocMin = TblConsD200("Documento")
                AcDocMax = TblConsD200("Documento")
                AcTotal = 0
                AcDesconto = 0
                AcDocumentoEspecie = TblConsD200("DocumentoEspecie")
                AcDocumentoSerie = TblConsD200("DocumentoSerie")
                AcChaveCte = TblConsD200("ChaveCte")
                AcCfop = TblConsD200("Cfop")
                '*****************************************************************************************************************
                AcContaContabil = ""
                AcValorTotal = 0
                AcPisPer = 0
                AcCofinsPer = 0
                AcPisBase = 0
                AcCofinsBase = 0
                AcCstPis = "00"
                AcCstCofins = "00"
                AcPis = 0
                AcCofins = 0
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
            AcDocMax = TblConsD200("Documento")
            AcTotal = AcTotal + TblConsD200("ValorContabil")
            AcDesconto = AcDesconto + TblConsD200("Desconto")
            AcDocumentoEspecie = TblConsD200("DocumentoEspecie")
            AcDocumentoSerie = TblConsD200("DocumentoSerie")
            AcChaveCte = TblConsD200("ChaveCte")
            AcCfop = TblConsD200("Cfop")
            '*********************************************************************************************************************
            SQL = "  SELECT" + Chr(13)
            SQL = SQL + "  L.Codigo AS Cfop," + Chr(13)
            SQL = SQL + "  NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
            SQL = SQL + "  C.Total AS ValorTotal," + Chr(13)
            SQL = SQL + "  C.AliquotaPis AS PisPer," + Chr(13)
            SQL = SQL + "  C.AliquotaCofins AS CofinsPer," + Chr(13)
            SQL = SQL + "  C.BasePisCofins AS PisBase," + Chr(13)
            SQL = SQL + "  C.BasePisCofins AS CofinsBase," + Chr(13)
            SQL = SQL + "  C.CstPisCofins AS CstPis," + Chr(13)
            SQL = SQL + "  C.CstPisCofins AS CstCofins," + Chr(13)
            SQL = SQL + "  C.ValorPis AS Pis," + Chr(13)
            SQL = SQL + "  C.ValorCofins AS Cofins" + Chr(13)
            SQL = SQL + "  FROM LivCte C," + Chr(13)
            SQL = SQL + "       LivCfop L" + Chr(13)
            SQL = SQL + "  WHERE C.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + "  AND   C.Registro = " + MSqlStr(Mid(TblConsD200("Registro"), 4))
            SQL = SQL + "  AND   C.Situacao <> '05'" + Chr(13)
            '*********************************************************************************************************************
            Set TblConsD201_D205 = AbreTabela.SqlSELECT(SQL)
            '*********************************************************************************************************************
            AcContaContabil = TblConsD201_D205("ContaContabil")
            AcValorTotal = AcValorTotal + TblConsD201_D205("ValorTotal")
            AcPisPer = TblConsD201_D205("PisPer")
            AcCofinsPer = TblConsD201_D205("CofinsPer")
            AcPisBase = AcPisBase + TblConsD201_D205("PisBase")
            AcCofinsBase = AcCofinsBase + TblConsD201_D205("CofinsBase")
            AcCfop = TblConsD201_D205("Cfop")
            AcCstPis = TblConsD201_D205("CstPis")
            AcCstCofins = TblConsD201_D205("CstCofins")
            AcPis = AcPis + TblConsD201_D205("Pis")
            AcCofins = AcCofins + TblConsD201_D205("Cofins")
            '*********************************************************************************************************************
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsD200("Data")
                ApCfop = TblConsD201_D205("Cfop")
                ApCstPis = TblConsD201_D205("CstPis")
                ApAliqPis = MVal(TblConsD201_D205("PisPer"))
                ApBasePis = TblConsD201_D205("PisBase")
                ApPis = TblConsD201_D205("Pis")
                ApCstCofins = TblConsD201_D205("CstCofins")
                ApAliqCofins = MVal(TblConsD201_D205("CofinsPer"))
                ApBaseCofins = TblConsD201_D205("CofinsBase")
                ApCofins = TblConsD201_D205("Cofins")
                ApBaseCred = MNull(TblConsD200("CodBaseCred"))
                ApRegFiscal = TblConsD200("RegFiscal")
                ApNatRec = ""
                ApOrigem = "D205"
                ApValorTrib = TblConsD200("ValorContabil")
                ApValorNaoTrib = TblConsD200("ValorContabil") - TblConsD200("ValorContabil")
                If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                   ApCodCont = "01"
                Else
                   ApCodCont = "51"
                End If
                ApTotal = TblConsD200("ValorContabil")
                ApSistema = Right(TblConsD200("Registro"), 10)
                ApProduto = "000000"
                '*****************************************************************************************************************
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
            Set TblConsD201_D205 = Nothing
            '*********************************************************************************************************************
            TblConsD200.MoveNext
            '*********************************************************************************************************************
        Wend
        '*************************************************************************************************************************
        GoSub GerarTxt
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Set TblConsD200 = Nothing
    '*****************************************************************************************************************************
    Exit Sub
    '*****************************************************************************************************************************
GerarTxt:
    '*****************************************************************************************************************************
    If Apuracao = False Then
        Print #1, "|";
        Print #1, "D200"; "|";                                                                                                                        '01-Tipo
        If MNull(AcDocumentoEspecie) = "CE" Then
            Print #1, Mid(AcChaveCte, 21, 2); "|";                                                                                                    '02-ModeLo Do Documento
        Else
            Print #1, "08"; "|";
        End If
        Print #1, "00"; "|";                                                                                                                          '03-Situação/00-Documento Regular
        Print #1, MNull(AcDocumentoSerie); "|";                                                                                                       '04-Série Do Documento
        Print #1, "|";                                                                                                                                '05-SubSérie
        Print #1, PFormat(AcDocMin, "#########"); "|";                                                                                                '06-Documento Inicial
        Print #1, PFormat(AcDocMax, "#########"); "|";                                                                                                '07-Documento Final
        Print #1, MNull(AcCfop); "|";                                                                                                                 '08-Série Do Documento
        Print #1, Format(AcDocumentoData, "DDMMYYYY"); "|";                                                                                           '09-EmIssão
        Print #1, Trim(PFormat(AcValorContabil, "9999999999#,##")); "|";                                                                              '10-Total
        Print #1, Trim(PFormat(AcDesconto, "9999999999#,##")); "|"                                                                                    '11-Desconto
        RD = RD + 1
        RD200 = RD200 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '*****************************************************************************************************************************
    '********************************************* REGISTRO D201 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO D201 "
    LblMns.Caption = "D201-Transporte": DoEvents
    '*****************************************************************************************************************************
    If Apuracao = False Then
        Print #1, "|";
        Print #1, "D201"; "|";                                                                                                                        '01-Tipo
        Print #1, AcCstPis; "|";                                                                                                                      '02-Código Da Situação Tributária
        Print #1, Trim(PFormat(AcValorTotal, "9999999999#,##")); "|";                                                                                 '03-Valor
        Print #1, Trim(PFormat(AcPisBase, "9999999999#,##")); "|";                                                                                    '04-Valor Base
        Print #1, Trim(PFormat(AcPisPer, "99#,##")); "|";                                                                                             '05-Alíquota Pis
        Print #1, Trim(PFormat(AcPis, "9999999999#,##")); "|";                                                                                        '06-Valor Do Pis
        Print #1, AcContaContabil; "|"                                                                                                                '07-Cta.Contabil
        '*************************************************************************************************************************
        RD = RD + 1
        RD201 = RD201 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '*****************************************************************************************************************************
    '********************************************* REGISTRO D205 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO D205 "
    LblMns.Caption = "D205-Transporte": DoEvents
    '*****************************************************************************************************************************
    If Apuracao = False Then
        Print #1, "|";
        Print #1, "D205"; "|";                                                                                                                        '01-Tipo
        Print #1, AcCstCofins; "|";                                                                                                                   '02-Código Da Situação Tributária
        Print #1, Trim(PFormat(AcValorTotal, "9999999999#,##")); "|";                                                                                 '03-Valor
        Print #1, Trim(PFormat(AcCofinsBase, "9999999999#,##")); "|";                                                                                 '04-Valor Base
        Print #1, Trim(PFormat(AcCofinsPer, "99#,##")); "|";                                                                                          '05-Alíquota Cofins
        Print #1, Trim(PFormat(AcCofins, "9999999999#,##")); "|";                                                                                     '06-Valor Do Cofins
        Print #1, AcContaContabil; "|"                                                                                                                '07-Cta.Contabil
        '*************************************************************************************************************************
        RD = RD + 1
        RD205 = RD205 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '*****************************************************************************************************************************
    Return
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_D500()
    '********************************************************************************************************************
   'If Apuracao = True Then Exit Sub   ' DARLAN PEDIU PARA ENTRAR EM 13/06/2023 (IMBATIVEL)
    If RegApur <> "2" Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO D500 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT       F.CnpjCpf AS CnpjCpf" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor F,CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    If ChkTrib.Value = True Then
       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " GROUP BY F.CnpjCpf" + Chr(13)
    SQL = SQL + " ORDER BY F.CnpjCpf"
    '****************************************************************************************************************************
    Set TblConsFornecedor = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFornecedor.EOF) Then
        While Not (TblConsFornecedor.EOF)
            SQL = ""
            SQL = SQL + " SELECT TRIM(P.Pessoas) AS Referencia, V.*" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + " SELECT G.*," + Chr(13)
            SQL = SQL + " NVL(L.CodBaseCred,'03') AS CodBaseCred" + Chr(13)
            SQL = SQL + " FROM EstGems G,CadFornecedor F,CadTipoMovimento T,LivCfop L" + Chr(13)
            SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
            If ChkTrib.Value = True Then
               SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
            End If
            SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Cfop = L.Codigo" + Chr(13)
            SQL = SQL + " AND   T.Telecomunicacao = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
            SQL = SQL + " AND   F.CnpjCpf = " + MSqlStr(TblConsFornecedor("CnpjCpf"))
            '****************************************************************************************************************************
            SQL = SQL + "      ) V,CodPessoas P" + Chr(13)
            SQL = SQL + " WHERE V.DocumentoEmitente = P.Codigo" + Chr(13)
            SQL = SQL + " AND P.Tipo='FOR'" + Chr(13)
            '****************************************************************************************************************************
            Set TblConsD500 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsD500.EOF) Then
                '****************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO D500 "
                LblMns.Caption = "D500-Telecomunicação": DoEvents
                '****************************************************************************************************************************
                TblConsD500.MoveFirst
                While Not (TblConsD500.EOF)
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D500"; "|";                                                                                                '01-TIPO
                        Print #1, "0"; "|";                                                                                                   '02-INDICADOR DO TIPO DE OPERAÇÃO:0-AQUISIÇÃO/1-PRESTAÇÃO
                        Print #1, "1"; "|";                                                                                                   '03-INDICADOR DO EMITENTE DO DOCUMENTO FISCAL:0-EMISSÃO PRÓPRIA/1-TERCEIROS
                        Print #1, Trim(TblConsD500("Referencia")); "|";                                                                       '04-PARTICIPANTE
                        Print #1, "22"; "|";                                                                                                  '05-MODELO DO DOCUMENTO
                        Print #1, "00"; "|";                                                                                                  '06-SITUAÇÃO/00-DOCUMENTO REGULAR
                        Print #1, MNull(TblConsD500("DocumentoSerie")); "|";                                                                  '07-SÉRIE DO DOCUMENTO
                        Print #1, "|";                                                                                                        '08-SUBSÉRIE
                        Print #1, PFormat(TblConsD500("Documento"), "#########"); "|";                                                        '09-DOCUMENTO
                        Print #1, Format(TblConsD500("DocumentoData"), "DDMMYYYY"); "|";                                                      '10-EMISSÃO
                        Print #1, Format(TblConsD500("Data"), "DDMMYYYY"); "|";                                                               '11-AQUISIÇÃO
                        Print #1, Trim(PFormat(TblConsD500("ValorContabil"), "9999999999#,##")); "|";                                         '12-TOTAL
                        Print #1, Trim(PFormat(TblConsD500("Desconto"), "9999999999#,##")); "|";                                              '13-DESCONTO
                        Print #1, Trim(PFormat(TblConsD500("ValorContabil"), "9999999999#,##")); "|";                                         '14-TOTAL PRESTAÇÃO SERVIÇO
                        Print #1, Trim(PFormat(TblConsD500("ValorContabil") - TblConsD500("BaseIcms"), "9999999999#,##")); "|";               '15-NÃO-TRIBUTADO
                        Print #1, "|";                                                                                                        '16-VALORES COBRADOS NOME TERCEIROS
                        Print #1, Trim(PFormat(TblConsD500("DespAces"), "9999999999#,##")); "|";                                              '17-TOTAL OUTRAS DESPESAS
                        Print #1, Trim(PFormat(TblConsD500("BaseIcms"), "9999999999#,##")); "|";                                              '18-BASE DE CÁLCULO DO ICMS
                        Print #1, Trim(PFormat(TblConsD500("Icms"), "9999999999#,##")); "|";                                                  '19-VALOR DO ICMS
                        Print #1, "|";                                                                                                        '20-INFORMAÇÃO COMPLEMENTAR
                        SQL = "SELECT       CreditoPisPer,CreditoCofinsPer FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsD500("TipoMovimento"))
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        Print #1, Trim(PFormat(TblConsD500("ValorContabil") * TblCons("CreditoPisPer"), "9999999999#,##")); "|";              '21-VALOR PIS
                        Print #1, Trim(PFormat(TblConsD500("ValorContabil") * TblCons("CreditoCofinsPer"), "9999999999#,##")); "|"            '22-VALOR COFINS
                        RD = RD + 1
                        RD500 = RD500 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO D501 ****************************************************************
                    '************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO D501 "
                    LblMns.Caption = "D501-Telecomunicação": DoEvents
                    '************************************************************************************************************
                    SQL = "SELECT      " + Chr(13)
                    SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                    SQL = SQL + " G.ValorContabil AS ValorTotal," + Chr(13)
                    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                    SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                    SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                    SQL = SQL + " I.Cfop AS Cfop," + Chr(13)
                    SQL = SQL + " I.CstPis AS CstPis," + Chr(13)
                    SQL = SQL + " I.CstCofins AS CstCofins," + Chr(13)
                    SQL = SQL + " I.Pis AS Pis," + Chr(13)
                    SQL = SQL + " I.Cofins AS Cofins" + Chr(13)
                    SQL = SQL + " FROM EstGems G," + Chr(13)
                    SQL = SQL + "      EstGemsItem I," + Chr(13)
                    SQL = SQL + "      CadTipoMovimento T," + Chr(13)
                    SQL = SQL + "      LivCfop L" + Chr(13)
                    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
                    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   G.Registro = " + MSqlStr(TblConsD500("Registro"))
                    '************************************************************************************************************
                    Set TblConsD501 = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D501"; "|";                                                                                               '01-TIPO
                        Print #1, TblConsD501("CstPis"); "|";                                                                                '02-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, Trim(PFormat(TblConsD501("ValorTotal"), "9999999999#,##")); "|";                                           '03-VALOR
                        Print #1, TblConsD500("CodBaseCred"); "|";                                                                           '04-NAT.BASE CREDITO-13-OUTRAS OPERAÇÕES COM DIREITO A CRÉDITO
                        Print #1, Trim(PFormat(TblConsD501("PisBase"), "9999999999#,##")); "|";                                              '05-VALOR BASE
                        Print #1, Trim(PFormat(TblConsD501("PisPer"), "99#,##")); "|";                                                       '06-ALÍQUOTA PIS
                        Print #1, Trim(PFormat(TblConsD501("Pis"), "9999999999#,##")); "|";                                                  '07-VALOR DO PIS
                        Print #1, TblConsD501("ContaContabil"); "|"                                                                          '08-CTA.CONTABIL
                        '************************************************************************************************************
                        RD = RD + 1
                        RD501 = RD501 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    '************************************************************************************************************
                    '***************************** REGISTRO D505 ****************************************************************
                    '************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO D505 "
                    LblMns.Caption = "D505-Telecomunicação": DoEvents
                    '************************************************************************************************************
                    SQL = "SELECT      " + Chr(13)
                    SQL = SQL + " NVL(L.Conta,L.ContaContabil) AS ContaContabil," + Chr(13)
                    SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
                    SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
                    SQL = SQL + " G.ValorContabil AS ValorTotal," + Chr(13)
                    SQL = SQL + " I.AliquotaPis AS PisPer," + Chr(13)
                    SQL = SQL + " I.AliquotaCofins AS CofinsPer," + Chr(13)
                    SQL = SQL + " I.Pis AS Pis," + Chr(13)
                    SQL = SQL + " I.Cofins AS Cofins" + Chr(13)
                    SQL = SQL + " FROM EstGems G," + Chr(13)
                    SQL = SQL + "      EstGemsItem I," + Chr(13)
                    SQL = SQL + "      CadTipoMovimento T," + Chr(13)
                    SQL = SQL + "      LivCfop L" + Chr(13)
                    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
                    SQL = SQL + " AND   I.Cfop = L.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
                    If ChkTrib.Value = True Then
                       SQL = SQL + " AND   G.IncidePisCofins IS NOT NULL" + Chr(13)
                    End If
                    SQL = SQL + " AND   G.Registro = " + MSqlStr(TblConsD500("Registro"))
                    '************************************************************************************************************
                    Set TblConsD505 = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Apuracao = False Then
                        Print #1, "|";
                        Print #1, "D505"; "|";                                                                                               '01-TIPO
                        Print #1, TblConsD501("CstCofins"); "|";                                                                             '02-CÓDIGO DA SITUAÇÃO TRIBUTÁRIA
                        Print #1, Trim(PFormat(TblConsD505("ValorTotal"), "9999999999#,##")); "|";                                           '03-VALOR
                        Print #1, TblConsD500("CodBaseCred"); "|";                                                                           '04-NAT.BASE CREDITO-13-OUTRAS OPERAÇÕES COM DIREITO A CRÉDITO
                        Print #1, Trim(PFormat(TblConsD505("CofinsBase"), "9999999999#,##")); "|";                                           '05-VALOR BASE
                        Print #1, Trim(PFormat(TblConsD505("CofinsPer"), "99#,##")); "|";                                                    '06-ALÍQUOTA COFINS
                        Print #1, Trim(PFormat(TblConsD505("Cofins"), "9999999999#,##")); "|";                                               '07-VALOR DO COFINS
                        Print #1, TblConsD505("ContaContabil"); "|"                                                                          '08-CTA.CONTABIL
                        '************************************************************************************************************
                        RD = RD + 1
                        RD505 = RD505 + 1
                        R9999 = R9999 + 1
                        AnalisaLinha
                    End If
                    If Apuracao = True Then
                        ApEmpresa = EmpresaBase
                        ApData = TblConsD500("Data")
                        ApCfop = TblConsD501("Cfop")
                        ApCstPis = TblConsD501("CstPis")
                        ApAliqPis = MVal(TblConsD501("PisPer"))
                        ApBasePis = TblConsD501("PisBase")
                        ApPis = TblConsD501("Pis")
                        ApCstCofins = TblConsD501("CstCofins")
                        ApAliqCofins = MVal(TblConsD505("CofinsPer"))
                        ApBaseCofins = TblConsD505("CofinsBase")
                        ApCofins = TblConsD505("Cofins")
                        ApBaseCred = MNull(TblConsD500("CodBaseCred"))
                        ApRegFiscal = TblConsD500("RegFiscal")
                        ApNatRec = ""
                        ApOrigem = "D505"
                        ApValorTrib = TblConsD500("ValorContabil")
                        ApValorNaoTrib = TblConsD500("ValorContabil") - TblConsD500("ValorContabil")
                        ApCodCont = ""
                        ApTotal = TblConsD500("ValorContabil")
                        ApSistema = TblConsD500("Registro")
                        ApProduto = "000000"
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                    End If
                    Set TblConsD501 = Nothing
                    Set TblConsD505 = Nothing
                    '************************************************************************************************************
                    TblConsD500.MoveNext
                    '************************************************************************************************************
                Wend
            End If
            Set TblConsD500 = Nothing
            '********************************************************************************************************************
            TblConsFornecedor.MoveNext
        Wend
    End If
    Set TblConsFornecedor = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_D990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO D990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    If RegApur <> "2" Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "D990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RD); "|"                                                                                                      '02-QUANTIDADE BLOCO D
    '****************************************************************************************************************************
    RD990 = RD990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_F001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO F001 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT       COUNT(*) FROM (" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF100" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF120" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF130" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF150" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF600" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                 ) A" + Chr(13)
    Set TblConsF001 = AbreTabela.SqlSELECT(SQL)
    If TblConsF001(0) = 0 Then
        Print #1, "|";
        Print #1, "F001"; "|";                                                                                                   '01-TIPO
        Print #1, "1"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    Else
        Print #1, "|";
        Print #1, "F001"; "|";                                                                                                   '01-TIPO
        Print #1, "0"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    End If
    '****************************************************************************************************************************
    RF = RF + 1
    RF001 = RF001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_F010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO F010 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT       COUNT(*) FROM (" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF100" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF120" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF130" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF150" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF600" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + "                  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                 ) A" + Chr(13)
    Set TblConsF001 = AbreTabela.SqlSELECT(SQL)
    If TblConsF001(0) <> 0 Then
        Print #1, "|";
        Print #1, "F010"; "|";                                                                                                       '01-TIPO
        Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|"                                                           '02-CNPJCPF
        RF = RF + 1
        RF010 = RF010 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
End Sub
Private Sub Registro_F100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO F100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F100 "
    LblMns.Caption = "F100-Demais Documentos": DoEvents
    '****************************************************************************************************************************
    SQL = "" + Chr(13)
    SQL = SQL + " SELECT P.Pessoas AS Referencia,V.*" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + " SELECT *" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND    " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + "      )V,CodPessoas P" + Chr(13)
    SQL = SQL + " WHERE  V.Codigo=P.Codigo" + Chr(13)
    SQL = SQL + " AND    P.Tipo='FOR'" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF100.EOF) Then
        TblConsF100.MoveFirst
        While Not (TblConsF100.EOF)
            '********************************************************************************************************************
            SQL = " SELECT Referencia FROM   CadProduto" + Chr(13)
            SQL = SQL + " WHERE  Codigo=" + MSqlStr(TblConsF100("Produto")) + Chr(13)
            '********************************************************************************************************************
            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
            REFERENCIA = TblConsPro("Referencia")
            Set TblConsPro = Nothing
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "F100"; "|";                                                                                                                '01-Tipo
                Print #1, MNull(TblConsF100("IndOper")); "|";                                                                                         '02-Indicador DO Tipo De Operação:0-Aquisição/1-Suj.Pgto ContR.Ois/2-Não Suj.
                Print #1, Trim(TblConsF100("Referencia")); "|";                                                                                       '03-Participante
                Print #1, MNull(REFERENCIA); "|";                                                                                                     '04-Item Produto
                Print #1, Format(TblConsF100("Data"), "DDMMYYYY"); "|";                                                                               '05-Data Operação
                Print #1, Trim(PFormat(TblConsF100("VlrOper"), "9999999999#,##")); "|";                                                               '06-Valor Operação
                Print #1, MNull(TblConsF100("CstPis")); "|";                                                                                          '07-CstPis
                Print #1, Trim(PFormat(TblConsF100("VlrBasePis"), "9999999999#,##")); "|";                                                            '08-Valor Base Pis
                Print #1, Trim(PFormat(TblConsF100("AliqPis"), "99#,####")); "|";                                                                     '09-Aliq Pis
                Print #1, Trim(PFormat(TblConsF100("VlrPis"), "9999999999#,##")); "|";                                                                '10-Valor Pis
                Print #1, MNull(TblConsF100("CstCofins")); "|";                                                                                       '11-CstCofins
                Print #1, Trim(PFormat(TblConsF100("VlrBaseCofins"), "9999999999#,##")); "|";                                                         '12-Valor Base Cofins
                Print #1, Trim(PFormat(TblConsF100("AliqCofins"), "99#,####")); "|";                                                                  '13-Aliq Cofins
                Print #1, Trim(PFormat(TblConsF100("VlrCofins"), "9999999999#,##")); "|";                                                             '14-Valor Cofins
                Print #1, MNull(TblConsF100("NatBaseCred")); "|";                                                                                     '15-NatBaseCred
                Print #1, MNull(TblConsF100("Indorigcred")); "|";                                                                                     '16-IndORigCred
                If MNull(TblConsF100("ContaContabil")) = "" Then
                    Conta = TblConsF100("Conta")
                Else
                    Conta = TblConsF100("ContaContabil")
                End If
                Print #1, Conta; "|";                                                                                                                 '17-ContaContabil
                Print #1, ; "|";                                                                                                                      '18-CCusto
                Print #1, MNull(TblConsF100("DescDocOper")); "|"                                                                                      '19-DescDocOper
            End If
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsF100("Data")
                ApCfop = "F100"
                ApCstPis = TblConsF100("CstPis")
                ApAliqPis = TblConsF100("AliqPis")
                ApBasePis = TblConsF100("VlrBasePis")
                ApPis = TblConsF100("VlrPis")
                ApCstCofins = TblConsF100("CstCofins")
                ApAliqCofins = TblConsF100("AliqCofins")
                ApBaseCofins = TblConsF100("VlrBaseCofins")
                ApCofins = TblConsF100("VlrCofins")
                ApBaseCred = MNull(TblConsF100("NatBaseCred"))
                ApRegFiscal = "0000000000"
                ApNatRec = MNull(TblConsF100("NatRec"))
                ApOrigem = "F100"
                ApValorTrib = TblConsF100("VlrBasePis")
                ApValorNaoTrib = 0
                If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                    If ApAliqPis = 1.65 Then
                        ApCodCont = "01"
                    Else
                        ApCodCont = "02"
                    End If
                Else
                    If ApAliqPis = 0.65 Then
                        ApCodCont = "51"
                    Else
                        ApCodCont = "52"
                    End If
                End If
                ApTotal = TblConsF100("VlrBasePis")
                ApSistema = "00000000"
                ApProduto = MNull(REFERENCIA)
                '****************************************************************************************************************
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '****************************************************************************************************************
            End If
            TblConsF100.MoveNext
            If Apuracao = False Then
                RF = RF + 1
                RF100 = RF100 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblConsF100 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F120()
    '****************************************************************************************************************************
    '********************************************* REGISTRO F120 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F120 "
    LblMns.Caption = "F120-Bens Incorporados": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsF120" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF120 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF120.EOF) Then
        TblConsF120.MoveFirst
        While Not (TblConsF120.EOF)
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "F120"; "|";                                                                                                '01-TIPO
                Print #1, MNull(TblConsF120("NatBaseCred")); "|";                                                                     '02-NATBASECRED
                Print #1, MNull(PFormat(TblConsF120("IdentBemImob"), "##")); "|";                                                     '03-IDENTBEMIMOB
                Print #1, MNull(TblConsF120("IndOrigCred")); "|";                                                                     '04-INDORIGCRED
                Print #1, MNull(TblConsF120("IndUtilBemImob")); "|";                                                                  '05-INDUTILBEMIMOB
                Print #1, Trim(PFormat(TblConsF120("VlrOperDep"), "9999999999#,##")); "|";                                            '06-VLROPERDEP
                Print #1, Trim(PFormat(TblConsF120("ParcOperNaoBcCred"), "9999999999#,##")); "|";                                     '07-PARCOPERNAOBCCRED
                Print #1, MNull(TblConsF120("CstPis")); "|";                                                                          '08-CSTPIS
                Print #1, Trim(PFormat(TblConsF120("VlrBasePis"), "9999999999#,##")); "|";                                            '09-VALOR BASE PIS
                Print #1, Trim(PFormat(TblConsF120("AliqPis"), "99#,####")); "|";                                                     '10-ALIQ PIS
                Print #1, Trim(PFormat(TblConsF120("VlrPis"), "9999999999#,##")); "|";                                                '11-VALOR PIS
                Print #1, MNull(TblConsF120("CstCofins")); "|";                                                                       '12-CSTCOFINS
                Print #1, Trim(PFormat(TblConsF120("VlrBaseCofins"), "9999999999#,##")); "|";                                         '13-VALOR BASE COFINS
                Print #1, Trim(PFormat(TblConsF120("AliqCofins"), "99#,####")); "|";                                                  '14-ALIQ COFINS
                Print #1, Trim(PFormat(TblConsF120("VlrCofins"), "9999999999#,##")); "|";                                             '15-VALOR COFINS
                If MNull(TblConsF120("ContaContabil")) = "" Then
                   Conta = TblConsF120("Conta")
                Else
                   Conta = TblConsF120("ContaContabil")
                End If
                Print #1, Conta; "|";                                                                                                 '16-ContaContabil
                Print #1, ; "|";                                                                                                      '17-CCUSTO
                Print #1, MNull(TblConsF120("DescDocOper")); "|"                                                                      '18-DESCDOCOPER
            End If
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsF120("Data")
                ApCfop = "F120"
                ApCstPis = TblConsF120("CstPis")
                ApAliqPis = TblConsF120("AliqPis")
                ApBasePis = TblConsF120("VlrBasePis")
                ApPis = TblConsF120("VlrPis")
                ApCstCofins = TblConsF120("CstCofins")
                ApAliqCofins = TblConsF120("AliqCofins")
                ApBaseCofins = TblConsF120("VlrBaseCofins")
                ApCofins = TblConsF120("VlrCofins")
                ApBaseCred = MNull(TblConsF120("NatBaseCred"))
                ApRegFiscal = "0000000000"
                ApNatRec = ""
                ApOrigem = "F120"
                ApValorTrib = TblConsF120("VlrBasePis")
                ApValorNaoTrib = 0
                If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                   ApCodCont = "01"
                Else
                   ApCodCont = "51"
                End If
                ApTotal = TblConsF120("VlrBasePis")
                ApSistema = "00000000"
                ApProduto = "000000"
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
            End If
            TblConsF120.MoveNext
            If Apuracao = False Then
                RF = RF + 1
                RF120 = RF120 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblConsF120 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F130()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F130 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F130 "
    LblMns.Caption = "F130-Bens Incorporados": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT  * FROM LivSpedPisCofinsF130" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF130 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF130.EOF) Then
        TblConsF130.MoveFirst
        While Not (TblConsF130.EOF)
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "F130"; "|";                                                                                                '01-TIPO
                Print #1, MNull(TblConsF130("NatBaseCred")); "|";                                                                     '02-NATBASECRED
                Print #1, PFormat(MNull(TblConsF130("IdentBemImob")), "##"); "|";                                                                    '03-IDENTBEMIMOB
                Print #1, MNull(TblConsF130("IndOrigCred")); "|";                                                                     '04-INDORIGCRED
                Print #1, MNull(TblConsF130("IndUtilBemImob")); "|";                                                                  '05-INDUTILBEMIMOB
                Print #1, Format(TblConsF130("Data"), "MMYYYY"); "|";                                                                 '06-MES_OPER_AQUIS
                Print #1, Trim(PFormat(TblConsF130("VlrOperAquis"), "9999999999#,##")); "|";                                          '07-VLROPERAQUIS
                Print #1, Trim(PFormat(TblConsF130("ParcOperNaoBcCred"), "9999999999#,##")); "|";                                     '08-PARCOPERNAOBCCRED
                Print #1, Trim(PFormat(TblConsF130("VlrBaseCred"), "9999999999#,##")); "|";                                           '09-VLRBASECRED
                Print #1, MNull(TblConsF130("IndNumParc")); "|";                                                                      '10-INDNUMPARC
                Print #1, MNull(TblConsF130("CstPis")); "|";                                                                          '11-CSTPIS
                Print #1, Trim(PFormat(TblConsF130("VlrBasePis"), "9999999999#,##")); "|";                                            '12-VALOR BASE PIS
                Print #1, Trim(PFormat(TblConsF130("AliqPis"), "99#,####")); "|";                                                     '13-ALIQ PIS
                Print #1, Trim(PFormat(TblConsF130("VlrPis"), "9999999999#,##")); "|";                                                '14-VALOR PIS
                Print #1, MNull(TblConsF130("CstCofins")); "|";                                                                       '15-CSTCOFINS
                Print #1, Trim(PFormat(TblConsF130("VlrBaseCofins"), "9999999999#,##")); "|";                                         '16-VALOR BASE COFINS
                Print #1, Trim(PFormat(TblConsF130("AliqCofins"), "99#,####")); "|";                                                  '17-ALIQ COFINS
                Print #1, Trim(PFormat(TblConsF130("VlrCofins"), "9999999999#,##")); "|";                                             '18-VALOR COFINS
                If MNull(TblConsF130("ContaContabil")) = "" Then
                   Conta = TblConsF130("Conta")
                Else
                   Conta = TblConsF130("ContaContabil")
                End If
                Print #1, Conta; "|";                                                                                                 '19-CONTACONTABIL
                Print #1, MNull(TblConsF130("CCusto")); "|";                                                                          '20-CCUSTO
                Print #1, MNull(TblConsF130("DescBemImob")); "|"                                                                      '21-DESCDOCOPER
            End If
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsF130("Data")
                ApCfop = "F130"
                ApCstPis = TblConsF130("CstPis")
                ApAliqPis = TblConsF130("AliqPis")
                ApBasePis = TblConsF130("VlrBasePis")
                ApPis = TblConsF130("VlrPis")
                ApCstCofins = TblConsF130("CstCofins")
                ApAliqCofins = TblConsF130("AliqCofins")
                ApBaseCofins = TblConsF130("VlrBaseCofins")
                ApCofins = TblConsF130("VlrCofins")
                ApBaseCred = MNull(TblConsF130("NatBaseCred"))
                ApRegFiscal = "0000000000"
                ApNatRec = ""
                ApOrigem = "F130"
                ApValorTrib = TblConsF130("VlrBasePis")
                ApValorNaoTrib = 0
                If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                   ApCodCont = "01"
                Else
                   ApCodCont = "51"
                End If
                ApTotal = TblConsF130("VlrBasePis")
                ApSistema = "00000000"
                ApProduto = "000000"
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
            End If
            TblConsF130.MoveNext
            If Apuracao = False Then
                RF = RF + 1
                RF130 = RF130 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblConsF130 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F150()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F150 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F150 "
    LblMns.Caption = "F150-Crédito Presumido": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT  * FROM LivSpedPisCofinsF150" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF150.EOF) Then
        TblConsF150.MoveFirst
        While Not (TblConsF150.EOF)
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "F150"; "|";                                                                                                '01-TIPO
                Print #1, MNull(TblConsF150("NatBaseCred")); "|";                                                                     '02-NATBASECRED
                Print #1, Trim(PFormat(TblConsF150("VlrTotEst"), "9999999999#,##")); "|";                                             '03-VLRTOTEST
                Print #1, Trim(PFormat(TblConsF150("EstImp"), "9999999999#,##")); "|";                                                '04-ESTIMP
                Print #1, Trim(PFormat(TblConsF150("VlrBaseEst"), "9999999999#,##")); "|";                                            '05-VLRBASEEST
                Print #1, Trim(PFormat(TblConsF150("VlrBaseMenEst"), "9999999999#,##")); "|";                                         '06-VLRBASEMENEST
                Print #1, MNull(TblConsF150("CstPis")); "|";                                                                          '07-CSTPIS
                Print #1, Trim(PFormat(TblConsF150("AliqPis"), "99#,####")); "|";                                                     '08-ALIQ PIS
                Print #1, Trim(PFormat(TblConsF150("VlrCredPis"), "9999999999#,##")); "|";                                            '09-VALOR PIS
                Print #1, MNull(TblConsF150("CstCofins")); "|";                                                                       '10-CSTCOFINS
                Print #1, Trim(PFormat(TblConsF150("AliqCofins"), "99#,####")); "|";                                                  '11-ALIQ COFINS
                Print #1, Trim(PFormat(TblConsF150("VlrCredCofins"), "9999999999#,##")); "|";                                         '12-VALOR COFINS
                Print #1, MNull(TblConsF150("DescEst")); "|";                                                                         '13-DESCEST
                If MNull(TblConsF150("ContaContabil")) = "" Then
                   Conta = TblConsF150("Conta")
                Else
                   Conta = TblConsF150("ContaContabil")
                End If
                Print #1, Conta; "|"                                                                                                  '14-CONTACONTABIL
            End If
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsF150("Data")
                ApCfop = "F150"
                ApCstPis = TblConsF150("CstPis")
                ApAliqPis = TblConsF150("AliqPis")
                ApBasePis = TblConsF150("VlrBasePis")
                ApPis = TblConsF150("VlrPis")
                ApCstCofins = TblConsF150("CstCofins")
                ApAliqCofins = TblConsF150("AliqCofins")
                ApBaseCofins = TblConsF150("VlrBaseCofins")
                ApCofins = TblConsF150("VlrCofins")
                ApBaseCred = MNull(TblConsF150("NatBaseCred"))
                ApRegFiscal = "0000000000"
                ApNatRec = ""
                ApOrigem = "F150"
                ApValorTrib = TblConsF150("VlrBasePis")
                ApValorNaoTrib = 0
                If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
                   ApCodCont = "01"
                Else
                   ApCodCont = "51"
                End If
                ApTotal = TblConsF150("VlrBasePis")
                ApSistema = "00000000"
                ApProduto = "000000"
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
            End If
            TblConsF150.MoveNext
            If Apuracao = False Then
                RF = RF + 1
                RF150 = RF150 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblConsF150 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F550()
    Exit Sub
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F550 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F550 "
    LblMns.Caption = "F550-Consolidação das Operações com Base no Lucro Presumido": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsF550" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF550 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF550.EOF) Then
        TblConsF550.MoveFirst
        While Not (TblConsF550.EOF)
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "F550"; "|";                                                                                                '01-TIPO
                Print #1, Trim(PFormat(TblConsF550("VlRecComp"), "9999999999#,##")); "|";                                             '02-VLRECCOMP
                Print #1, MNull(TblConsF550("CstPis")); "|";                                                                          '03-CSTPIS
                Print #1, Trim(PFormat(TblConsF550("VlDescPis"), "9999999999#,##")); "|";                                             '04-VLDESCPIS
                Print #1, Trim(PFormat(TblConsF550("VlBcPis"), "9999999999#,##")); "|";                                               '05-VLBCPIS
                Print #1, Trim(PFormat(TblConsF550("AliqPis"), "99#,####")); "|";                                                     '06-ALIQ PIS
                Print #1, Trim(PFormat(TblConsF550("VlPis"), "9999999999#,##")); "|";                                                 '07-VALOR PIS
                Print #1, MNull(TblConsF550("CstCofins")); "|";                                                                       '08-CSTCofins
                Print #1, Trim(PFormat(TblConsF550("VlDescCofins"), "9999999999#,##")); "|";                                          '09-VLDESCCofins
                Print #1, Trim(PFormat(TblConsF550("VlBcCofins"), "9999999999#,##")); "|";                                            '10-VLBCCofins
                Print #1, Trim(PFormat(TblConsF550("AliqCofins"), "99#,####")); "|";                                                  '11-ALIQ Cofins
                Print #1, Trim(PFormat(TblConsF550("VlCofins"), "9999999999#,##")); "|";                                              '12-VALOR Cofins
                Print #1, MNull(TblConsF550("CodMod")); "|";                                                                          '13-CODMOD
                Print #1, MNull(TblConsF550("Cfop")); "|";                                                                            '14-CFOP
                If MNull(TblConsF550("ContaContabil")) = "" Then
                   Conta = TblConsF550("Conta")
                Else
                   Conta = TblConsF550("ContaContabil")
                End If
                Print #1, Conta; "|";                                                                                                 '15-CONTACONTABIL
                Print #1, MNull(TblConsF550("Infocompl")); "|"                                                                        '16-INFOCOMPL
            End If
            If Apuracao = True Then
                ApEmpresa = EmpresaBase
                ApData = TblConsF550("Data")
                ApCfop = TblConsF550("Cfop")
                ApCstPis = TblConsF550("CstPis")
                ApAliqPis = TblConsF550("AliqPis")
                ApBasePis = TblConsF550("VlBcPis")
                ApPis = TblConsF550("VlPis")
                ApCstCofins = TblConsF550("CstCofins")
                ApAliqCofins = TblConsF550("AliqCofins")
                ApBaseCofins = TblConsF550("VlBcCofins")
                ApCofins = TblConsF550("VlCofins")
                ApBaseCred = ""
                ApRegFiscal = "0000000000"
                ApNatRec = ""
                ApOrigem = "F550"
                ApValorTrib = TblConsF550("VlBcPis")
                ApValorNaoTrib = 0
                ApCodCont = ""
                ApTotal = TblConsF550("VlBcPis")
                ApSistema = "00000000"
                ApProduto = "000000"
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
            End If
            TblConsF550.MoveNext
            If Apuracao = False Then
                RF = RF + 1
                RF550 = RF550 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblConsF550 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F600()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F600 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F600 "
    LblMns.Caption = "F600-Contribuição Retida na Fonte": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsF600" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF600.EOF) Then
        TblConsF600.MoveFirst
        While Not (TblConsF600.EOF)
            Print #1, "|";
            Print #1, "F600"; "|";                                                                                                '01-TIPO
            Print #1, MNull(TblConsF600("IndNatRet")); "|";                                                                       '02-INDNATRET
            Print #1, Format(TblConsF600("Data"), "DDMMYYYY"); "|";                                                               '03-DATA OPERAÇÃO
            Print #1, Trim(PFormat(TblConsF600("VlrBaseRet"), "9999999999#,##")); "|";                                            '04-VLRBASERET
            Print #1, Trim(PFormat(TblConsF600("VlrRet"), "9999999999#,##")); "|";                                                '05-VLRRET
            Print #1, MNull(TblConsF600("CodReceita")); "|";                                                                      '06-CODRECEITA
            Print #1, MNull(TblConsF600("IndNatRec")); "|";                                                                       '07-INDNATREC
            Print #1, MNull(TblConsF600("Cnpj")); "|";                                                                            '08-CNPJ
            Print #1, Trim(PFormat(TblConsF600("VlrRetPis"), "9999999999#,##")); "|";                                             '09-VLRRETPIS
            Print #1, Trim(PFormat(TblConsF600("VlrRetCofins"), "9999999999#,##")); "|";                                          '10-VLRRETCOFINS
            Print #1, MNull(TblConsF600("IndDec")); "|"                                                                           '11-INDNATREC
            TblConsF600.MoveNext
            RF = RF + 1
            RF600 = RF600 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblConsF600 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F700()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F700 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F700 "
    LblMns.Caption = "F700-Deduções Diversas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT  * FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF700 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF700.EOF) Then
        TblConsF700.MoveFirst
        While Not (TblConsF700.EOF)
            Print #1, "|";
            Print #1, "F700"; "|";                                                                                                '01-TIPO
            Print #1, MNull(TblConsF700("IndOrigDed")); "|";                                                                      '02-INDORIGDED
            Print #1, MNull(TblConsF700("IndNatDed")); "|";                                                                       '03-INDNATDED
            Print #1, Trim(PFormat(TblConsF700("VlrDedPis"), "9999999999#,##")); "|";                                             '04-VLRDEDPIS
            Print #1, Trim(PFormat(TblConsF700("VlrDeDCofins"), "9999999999#,##")); "|";                                          '05-VLRDEDCOFINS
            Print #1, Trim(PFormat(TblConsF700("VlrBaseOper"), "9999999999#,##")); "|";                                           '06-VLRBASEOPER
            Print #1, MNull(TblConsF700("Cnpj")); "|";                                                                            '07-CNPJ
            Print #1, MNull(TblConsF700("Infcomplem")); "|"                                                                       '08-INFCOMPLEM
            TblConsF700.MoveNext
            RF = RF + 1
            RF700 = RF700 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblConsF700 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F800()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO F800 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO F800 "
    LblMns.Caption = "F800-Deduções Diversas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT  * FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblConsF800 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsF800.EOF) Then
        TblConsF800.MoveFirst
        While Not (TblConsF800.EOF)
            Print #1, "|";
            Print #1, "F800"; "|";                                                                                                '01-TIPO
            Print #1, MNull(TblConsF800("IndNatEven")); "|";                                                                      '02-Indnateven
            Print #1, Format(TblConsF800("Data"), "DDMMYYYY"); "|";                                                               '03-DATA EVENTO
            Print #1, MNull(TblConsF800("CnpjSuced")); "|";                                                                       '04-CNPJSUCED
            Print #1, MNull(TblConsF800("PaContCred")); "|";                                                                      '05-PACONTCRED
            Print #1, MNull(TblConsF800("CodCred")); "|";                                                                         '06-CODCRED
            Print #1, Trim(PFormat(TblConsF800("VlrCredPis"), "9999999999#,##")); "|";                                            '07-VLRCREDPIS
            Print #1, Trim(PFormat(TblConsF800("VlrCredCofins"), "9999999999#,##")); "|";                                         '08-VLRCREDCOFINS
            Print #1, Trim(PFormat(TblConsF800("PerCredCis"), "9999999999#,##")); "|"                                             '09-PERCREDCIS
            TblConsF800.MoveNext
            RF = RF + 1
            RF800 = RF800 + 1
            R9999 = R9999 + 1
            AnalisaLinha
        Wend
    End If
    Set TblConsF800 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_F990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO F990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "F990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RF); "|"                                                                                                      '02-QUANTIDADE BLOCO F
    '****************************************************************************************************************************
    RF990 = RF990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_M001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M001 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT       COUNT(*) FROM (" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM400" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  UNION ALL" + Chr(13)
    SQL = SQL + "                  SELECT       Registro FROM LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + "                  WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + "                  AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                 ) A" + Chr(13)
    Set TblConsM001 = AbreTabela.SqlSELECT(SQL)
    If TblConsM001(0) = 0 Then
        Print #1, "|";
        Print #1, "M001"; "|";                                                                                                   '01-TIPO
        Print #1, "1"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    Else
        Print #1, "|";
        Print #1, "M001"; "|";                                                                                                   '01-TIPO
        Print #1, "0"; "|"                                                                                                       '02-1 SEM MOVIMENTO
    End If
    '****************************************************************************************************************************
    RM = RM + 1
    RM001 = RM001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    Set TblConsM001 = Nothing
End Sub
Private Sub Registro_M100()
    '***************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '***************************************************************************************************************************
    '********************************************* REGISTRO M100 ***************************************************************
    '***************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M100 "
    LblMns.Caption = "M100-Credito de PisPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND VlBcPis> = 0" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM100.EOF) Then
        TblConsM100.MoveFirst
        While Not (TblConsM100.EOF)
            '*******************************************************************************************************************
            Me.Caption = "Processando : REGISTRO M100 "
            LblMns.Caption = "M100-Credito de PisPasep": DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M100"; "|";                                                                                                '01-TIPO
            Print #1, MNull(TblConsM100("CodCred")); "|";                                                                         '02-CODCRED
            Print #1, MNull(TblConsM100("IndCredOri")); "|";                                                                      '03-INDCREDORI
            Print #1, Trim(PFormat(TblConsM100("VlBcPis"), "9999999999#,##")); "|";                                               '04-VLBCPIS
            Print #1, Trim(PFormat(TblConsM100("AliqPis"), "9#,####")); "|";                                                      '05-ALIQPIS
            Print #1, Trim(PFormat(TblConsM100("QuantBcPis"), "9999999999#,##")); "|";                                            '06-QUANTBCPIS
            If MVal(TblConsM100("AliqPisQuant")) <> 0 Then
                Print #1, Trim(PFormat(TblConsM100("AliqPisQuant"), "9999999999#,##")); "|";                                      '07-ALIQPISQUANT
            Else
                Print #1, "|";
            End If
            Print #1, Trim(PFormat(TblConsM100("VlCred"), "9999999999#,##")); "|";                                                '08-VLCRED
            Print #1, Trim(PFormat(TblConsM100("VlAjusAcres"), "9999999999#,##")); "|";                                           '09-VLAJUSACRES
            Print #1, Trim(PFormat(TblConsM100("VlAjusReduc"), "9999999999#,##")); "|";                                           '10-VLAJUSREDUC
            Print #1, Trim(PFormat(TblConsM100("VlCredDif"), "9999999999#,##")); "|";                                             '11-VLCREDDIF
            Print #1, Trim(PFormat(TblConsM100("VlCredDisp"), "9999999999#,##")); "|";                                            '12-VLCREDDISP
            If (MVal(TblConsM100("VlBcPis")) = 0 And MVal(TblConsM100("QuantBcPis")) = 0 And _
                MVal(TblConsM100("AliqPisQuant")) = 0 And MVal(TblConsM100("VlCred")) = 0 And _
                MVal(TblConsM100("VlAjusAcres")) = 0 And MVal(TblConsM100("VlAjusReduc")) = 0 And _
                MVal(TblConsM100("VlCredDif")) = 0 And MVal(TblConsM100("VlCredDisp")) = 0 And _
                MVal(TblConsM100("VlCredDesc")) = 0 And MVal(TblConsM100("SldCred")) = 0) Then
                Print #1, "0"; "|";                                                                                               '13-INDDESCCRED
            Else
                Print #1, MNull(TblConsM100("IndDescCred")); "|";                                                                 '13-INDDESCCRED
            End If
            Print #1, Trim(PFormat(TblConsM100("VlCredDesc"), "9999999999#,##")); "|";                                            '14-VLCREDDESC
            Print #1, Trim(PFormat(TblConsM100("SldCred"), "9999999999#,##")); "|"                                                '15-SLDCRED
            '********************************************************************************************************************
            RM = RM + 1
            RM100 = RM100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT   * FROM LivSpedPisCofinsM105" + Chr(13)
            SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
            SQL = SQL + " AND Registro = " + MSqlStr(TblConsM100("Registro")) + Chr(13)
            Set TblConsM105 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM105.EOF) Then
                '****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO M105 "
                LblMns.Caption = "M105-Detalhamento do Credito": DoEvents
                '****************************************************************************************************************
                TblConsM105.MoveFirst
                While Not (TblConsM105.EOF)
                    Print #1, "|";
                    Print #1, "M105"; "|";                                                                                         '01-TIPO
                    Print #1, MNull(TblConsM105("NatBcCred")); "|";                                                                '02-NATBCCRED
                    Print #1, MNull(TblConsM105("CstPis")); "|";                                                                   '03-CSTPIS
                    Print #1, Trim(PFormat(TblConsM105("VlBcPisTot"), "9999999999#,##")); "|";                                     '04-VLBCPISTOT
                    Print #1, Trim(PFormat(TblConsM105("VlBcPisCum"), "9999999999#,##")); "|";                                     '05-VLBCPISCUM
                    Print #1, Trim(PFormat(TblConsM105("VlBcPisNc"), "9999999999#,##")); "|";                                      '06-VLBCPISNC
                    Print #1, Trim(PFormat(TblConsM105("VlBcPis"), "9999999999#,##")); "|";                                        '07-VLBCPIS
                    If MVal(TblConsM105("QuantBcPisTot")) <> 0 Then
                        Print #1, Trim(PFormat(TblConsM105("QuantBcPisTot"), "9999999999#,##")); "|";                              '08-QUANTBCPISTOT
                    Else
                        Print #1, "|";
                    End If
                    Print #1, Trim(PFormat(TblConsM105("QuantBcPis"), "9999999999#,##")); "|";                                     '09-QUANTBCPIS
                    Print #1, MNull(TblConsM105("DescCred")); "|"                                                                  '10-DESCCRED
                    '************************************************************************************************************
                    RM = RM + 1
                    RM105 = RM105 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    TblConsM105.MoveNext
                Wend
            End If
            Set TblConsM105 = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT * FROM LivSpedPisCofinsM110" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM100("Registro"))
            SQL = SQL + " AND   CodCred = " + MSqlStr(MNull(TblConsM100("CodCred"))) + Chr(13)
            SQL = SQL + " AND   IndCredOri = " + MSqlStr(MNull(TblConsM100("IndCredOri"))) + Chr(13)
            Set TblConsM110 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM110.EOF) Then
               TblConsM110.MoveFirst
               While Not (TblConsM110.EOF)
                    Print #1, "|";
                    Print #1, "M110"; "|";                                                                                     '01-TIPO
                    Print #1, MNull(TblConsM110("IndAj")); "|";                                                                '02-INDAJ
                    Print #1, Trim(PFormat(TblConsM110("VlAj"), "9999999999#,##")); "|";                                       '03-VLAJ
                    Print #1, PFormat(TblConsM110("CodAj"), "##"); "|";                                                        '04-CODAJ
                    Print #1, MNull(TblConsM110("NumDoc")); "|";                                                               '05-NUMDOC
                    Print #1, MNull(TblConsM110("DescRaj")); "|";                                                              '06-DESCRAJ
                    Print #1, Format(TblConsM110("DtRef"), "DDMMYYYY"); "|"                                                    '07-DTREF
                    RM = RM + 1
                    RM110 = RM110 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    Print #1, "|";
                    Print #1, "M115"; "|";                                                                                     '01-TIPO
                    Print #1, Trim(PFormat(TblConsM110("VlAj"), "9999999999#,##")); "|";                                       '02-DET_VALOR_AJ
                    Print #1, MNull(TblConsM110("CstPis")); "|";                                                               '03-CST_PIS
                    Print #1, Trim(PFormat(TblConsM110("VlAj"), "9999999999#,##")); "|";                                       '04-DET_BC_CRED
                    Print #1, Trim(PFormat(TblConsM110("AliqPis"), "99#,##")); "|";                                            '05-DET_ALIQ
                    Print #1, Format(TblConsM110("DtRef"), "DDMMYYYY"); "|";                                                   '06-DT_OPER_AJ
                    Print #1, MNull(TblConsM110("DescRaj")); "|";                                                              '07-DESC_AJ
                    If MNull(TblConsM110("ContaContabil")) = "" Then
                        Conta = TblConsM110("Cod_Cta")
                    Else
                        Conta = TblConsM110("ContaContabil")
                    End If
                    Print #1, Conta; "|";                                                                                      '08-ContaContabil
                    Print #1, MNull(TblConsM110("Info_Compl")); "|"                                                            '09-INFO_COMPL
                    RM = RM + 1
                    RM115 = RM115 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    TblConsM110.MoveNext
               Wend
            End If
            Set TblConsM110 = Nothing
            '********************************************************************************************************************
            TblConsM100.MoveNext
        Wend
    End If
    Set TblConsM100 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M200()
   '****************************************************************************************************************************
    Dim ProcDescIcms As Boolean
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(TxtDataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       ProcDescIcms = True
    Else
       ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '***************************************************************************************************************************
    '*****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '*****************************************************************************************************************************
    '********************************************* REGISTRO M200 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M200 "
    LblMns.Caption = "M200-Credito de PisPasep": DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblConsM200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM200.EOF) Then
        TblConsM200.MoveFirst
        While Not (TblConsM200.EOF)
            Print #1, "|";
            Print #1, "M200"; "|";                                                                                                                    '01-Tipo
            Print #1, Trim(PFormat(TblConsM200("VlTotContNcper"), "9999999999#,##")); "|";                                                            '02-VlTotContNcper
            Print #1, Trim(PFormat(TblConsM200("VlTotCredDesc"), "9999999999#,##")); "|";                                                             '03-VlTOTCredDesc
            Print #1, Trim(PFormat(TblConsM200("VlTotCredDescAnt"), "9999999999#,##")); "|";                                                          '04-VlTOTCredDescANT
            Print #1, Trim(PFormat(TblConsM200("VlTotContNcdev"), "9999999999#,##")); "|";                                                            '05-VlTotContNcdeV
            Print #1, Trim(PFormat(TblConsM200("VlRetNc"), "9999999999#,##")); "|";                                                                   '06-VlrEtnc
            Print #1, Trim(PFormat(TblConsM200("VlOutDedNc"), "9999999999#,##")); "|";                                                                '07-VlOutdeDnc
            Print #1, Trim(PFormat(TblConsM200("VlContNcRec"), "9999999999#,##")); "|";                                                               '08-VlContNcRec
            Print #1, Trim(PFormat(TblConsM200("VlTotContCumper"), "9999999999#,##")); "|";                                                           '09-VlTotContCumper
            Print #1, Trim(PFormat(TblConsM200("VlRetCum"), "9999999999#,##")); "|";                                                                  '10-VlrEtcum
            Print #1, Trim(PFormat(TblConsM200("VlOutDedCum"), "9999999999#,##")); "|";                                                               '11-VlOutdeDCUm
            Print #1, Trim(PFormat(TblConsM200("VlContCumRec"), "9999999999#,##")); "|";                                                              '12-VlContCumRec
            Print #1, Trim(PFormat(TblConsM200("VlTotContRec"), "9999999999#,##")); "|"                                                               '13-VlTotContRec
            '*********************************************************************************************************************
            RM = RM + 1
            RM200 = RM200 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            If CDate(TblWorkEmp("Data")) >= CDate("01/01/2014") Then
                If MVal(TblConsM200("VlContNcRec")) <> 0 Then
                    Print #1, "|";
                    Print #1, "M205"; "|";                                                                                                            '01-Tipo
                    Print #1, "08"; "|";                                                                                                              '02-Num_Campo
                    Print #1, MNull(TblConsLivEmpresa("DctfPis")); "|";                                                                               '03-Cod_Rec
                    Print #1, Trim(PFormat(TblConsM200("VlContNcRec"), "9999999999#,##")); "|"                                                        '04-Vl_Debito
                    RM = RM + 1
                    RM205 = RM205 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
                If MVal(TblConsM200("VlContCumRec")) <> 0 Then
                    Print #1, "|";
                    Print #1, "M205"; "|";                                                                                                            '01-Tipo
                    Print #1, "12"; "|";                                                                                                              '02-Num_Campo
                    Print #1, MNull(TblConsLivEmpresa("DctfPis")); "|";                                                                               '03-Cod_Rec
                    Print #1, Trim(PFormat(TblConsM200("VlContCumRec"), "9999999999#,##")); "|"                                                       '04-Vl_Debito
                    RM = RM + 1
                    RM205 = RM205 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
            End If
            '*********************************************************************************************************************
            SQL = " SELECT * FROM   LivSpedPisCofinsM210" + Chr(13)
            SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " ORDER BY CodCont,Registro " + Chr(13)
            Set TblConsM210 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM210.EOF) Then
                '*****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO M210 "
                LblMns.Caption = "M210-Detalhamento do Credito": DoEvents
                '*****************************************************************************************************************
                TblConsM210.MoveFirst
                '*****************************************************************************************************************
                While Not (TblConsM210.EOF)
                    Print #1, "|";
                    Print #1, "M210"; "|";                                                                                                            '01-Tipo
                    Print #1, MNull(TblConsM210("CodCont")); "|";                                                                                     '02-CodCont
                    Print #1, Trim(PFormat(TblConsM210("VlRecBrt"), "9999999999#,##")); "|";                                                          '03-VlrEcBrt
                    Print #1, Trim(PFormat(TblConsM210("VlBcCont"), "9999999999#,##")); "|";                                                          '04-VlBcCont
                    Print #1, Trim(PFormat(TblConsM210("VlAjusAcresBcPis"), "9999999999#,##")); "|";                                                  '05-Vl_Ajus_Acres_Bc_Pis
                    Print #1, Trim(PFormat(TblConsM210("VlAjusReducBcPis"), "9999999999#,##")); "|";                                                  '06-Vl_Ajus_Reduc_Bc_Pis
                    Print #1, Trim(PFormat(TblConsM210("VlBContAjus"), "9999999999#,##")); "|";                                                       '07-Vl_Bc_Cont_Ajus
                    Print #1, Trim(PFormat(TblConsM210("AliqPis"), "99#,####")); "|";                                                                 '08-AliqPis
                    Print #1, Trim(PFormat(TblConsM210("QuantBcPis"), "9999999999#,##")); "|";                                                        '09-QuantBcPis
                    If MVal(TblConsM210("AliqPisQuant")) <> 0 Then
                        Print #1, Trim(PFormat(TblConsM210("AliqPisQuant"), "9999999999#,##")); "|";                                                  '10-AliqPisQuant
                    Else
                        Print #1, "|";
                    End If
                    Print #1, Trim(PFormat(TblConsM210("VlContApur"), "9999999999#,##")); "|";                                                        '11-VlContaPur
                    Print #1, Trim(PFormat(TblConsM210("VlAjusAcres"), "9999999999#,##")); "|";                                                       '12-VlAjusAcres
                    Print #1, Trim(PFormat(TblConsM210("VlAjusReduc"), "9999999999#,##")); "|";                                                       '13-VlAjusReduc
                    Print #1, Trim(PFormat(TblConsM210("VlContDifer"), "9999999999#,##")); "|";                                                       '14-VlContDIFEr
                    Print #1, Trim(PFormat(TblConsM210("VlContDiferAnt"), "9999999999#,##")); "|";                                                    '15-VlContDIFErant
                    Print #1, Trim(PFormat(TblConsM210("VlContPer"), "9999999999#,##")); "|"                                                          '16-VlContPEr
                    '*************************************************************************************************************
                    RM = RM + 1
                    RM210 = RM210 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '*************************************************************************************************************
                    If LayOutPresumido = True And EmpresaUF = "MG" Then
                        '*********************************************************************************************************
                        SQL = " SELECT * FROM LivSpedPisCofinsM215Pr" + Chr(13)
                        SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " ORDER BY Registro,Sequencia" + Chr(13)
                        Set TblConsM215 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsM215.EOF) Then
                            '*****************************************************************************************************
                            TblConsM215.MoveFirst
                            '*****************************************************************************************************
                            While Not (TblConsM215.EOF)
                                '*************************************************************************************************
                                Print #1, "|";
                                Print #1, "M215"; "|";                                                                                            '01-Tipo
                                Print #1, MNull(TblConsM215("IndAjBc")); "|";                                                                     '02-Ind_Aj_Bc    0-Redução 1-Acréscimo
                                Print #1, Trim(PFormat(TblConsM215("VlAjBc"), "9999999999#,##")); "|";                                            '03-Vl_Aj_Bc     Valor Do Ajuste de Base de Calculo
                                Print #1, TblConsM215("CodAjbc"); "|";                                                                            '04-Cod_Aj_Bc    Tabela 4.3.18
                                Print #1, MNull(TblConsM215("Documento")); "|";                                                                   '05-Num_Doc-Processo
                                Print #1, MNull(TblConsM215("Descricao")); "|";                                                                   '06-Descr_Aj_Bc
                                Print #1, Format(TblConsM215("DtRef"), "DDMMYYYY"); "|";                                                          '07-Dt_Ref
                                Print #1, MNull(TblConsM215("Conta")); "|";                                                                       '08-Cod_Cta
                                Print #1, PFormat(TblConsM215("CnpjEstabel"), " {##############}"); "|";                                          '09-Cnpj
                                Print #1, MNull(TblConsM215("Info_ComPl")); "|"                                                                   '10-Info_ComPl
                                '*************************************************************************************************
                                RM = RM + 1
                                RM215 = RM215 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                                '*************************************************************************************************
                                TblConsM215.MoveNext
                                '*************************************************************************************************
                            Wend
                            '*****************************************************************************************************
                        End If
                        Set TblConsM215 = Nothing
                        '*********************************************************************************************************
                        'SQL = " SELECT *" + Chr(13)
                        'SQL = SQL + " FROM   (" + Chr(13)
                        'SQL = SQL + "       SELECT" + Chr(13)
                        'SQL = SQL + "       IndAj," + Chr(13)
                        'SQL = SQL + "       VlAj," + Chr(13)
                        'SQL = SQL + "       CodAj," + Chr(13)
                        'SQL = SQL + "       CstPis," + Chr(13)
                        'SQL = SQL + "       AliqPis," + Chr(13)
                        'SQL = SQL + "       Cod_Cta," + Chr(13)
                        'SQL = SQL + "       ContaContabil," + Chr(13)
                        'SQL = SQL + "       NumDoc," + Chr(13)
                        'SQL = SQL + "       DescRaj," + Chr(13)
                        'SQL = SQL + "       DtRef," + Chr(13)
                        'SQL = SQL + "       Info_Compl" + Chr(13)
                        'SQL = SQL + "       FROM   LivSpedPisCofinsM220" + Chr(13)
                        'SQL = SQL + "       WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        'SQL = SQL + "       AND   TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                        'SQL = SQL + "       AND   CodCont = " + MSqlStr(TblConsM210("CodCont")) + Chr(13)
                        'SQL = SQL + " )" + Chr(13)
                        'Set TblConsM220 = AbreTabela.SqlSELECT(SQL)
                        'If Not (TblConsM220.EOF) Then
                        'TblConsM220.MoveFirst
                        'While Not (TblConsM220.EOF)
                        '    Print #1, "|";
                        '    Print #1, "M220"; "|";                                                                                                '01-Tipo
                        '    Print #1, MNull(TblConsM220("IndAj")); "|";                                                                           '02-IndAj
                        '    Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                                  '03-VlAj
                        '    Print #1, PFormat(TblConsM220("CodAj"), "##"); "|";                                                                   '04-CodAj
                        '    Print #1, MNull(TblConsM220("NumDoc")); "|";                                                                          '05-NumDoc
                        '    Print #1, MNull(TblConsM220("DescRaj")); "|";                                                                         '06-DescrAj
                        '    Print #1, Trim(Format(TblConsM220("DtRef"), "DDMMYYYY")); "|"                                                         '07-DtRef
                        '    '*************************************************************************************************
                        '    RM = RM + 1
                        '    RM220 = RM220 + 1
                        '    R9999 = R9999 + 1
                        '    AnalisaLinha
                        '    '*************************************************************************************************
                        '    If CDate(TxtDataInicio) >= CDate("01/10/2015") Then
                        '        Print #1, "|";
                        '        Print #1, "M225"; "|";                                                                                            '01-Tipo
                        '        Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                              '02-deT_Valor_Aj
                        '        Print #1, MNull(TblConsM220("CstPis")); "|";                                                                      '03-Cst_Pis
                        '        Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                              '04-deT_Bc_Cred
                        '        Print #1, Trim(PFormat(TblConsM220("AliqPis"), "99#,##")); "|";                                                   '05-deT_Aliq
                        '        Print #1, Format(TblConsM220("DtRef"), "DDMMYYYY"); "|";                                                          '06-Dt_Oper_Aj
                        '        Print #1, MNull(TblConsM220("DescRaj")); "|";                                                                     '07-Desc_Aj
                        '        If MNull(TblConsM220("ContaContabil")) = "" Then
                        '            Conta = TblConsM220("Cod_Cta")
                        '        Else
                        '            Conta = TblConsM220("ContaContabil")
                        '        End If
                        '        Print #1, Conta; "|";                                                                                             '08-ContaContabil
                        '        Print #1, MNull(TblConsM220("Info_Compl")); "|"                                                                   '09-Info_ComPl
                        '        RM = RM + 1
                        '        RM225 = RM225 + 1
                        '        R9999 = R9999 + 1
                        '        AnalisaLinha
                        '    End If
                        '    '*************************************************************************************************
                        '    TblConsM220.MoveNext
                        '    '*************************************************************************************************
                        'Wend
                        'End If
                        '*********************************************************************************************************
                    Else
                        If (EmpresaUF = "RS" And ProcDescIcms = True) Or (MNull(TblConsM210("CodCont")) = "01" And ProcDescIcms = False) Then
                        If EmpresaUF = "RS" And ReduzIcmsM210 = 0 Then GoTo 1500
                            SQL = " SELECT * FROM   LivSpedPisCofinsM215" + Chr(13)
                            SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                            SQL = SQL + " ORDER BY Registro" + Chr(13)
                            Set TblConsM215 = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsM215.EOF) Then
                                '*************************************************************************************************
                                TblConsM215.MoveFirst
                                '*************************************************************************************************
                                While Not (TblConsM215.EOF)
                                    Print #1, "|";
                                    Print #1, "M215"; "|";                                                                                            '01-Tipo
                                    Print #1, MNull(TblConsM215("IndAjBc")); "|";                                                                     '02-Ind_Aj_Bc    0-Redução 1-Acréscimo
                                    Print #1, Trim(PFormat(TblConsM215("VlAjBc"), "9999999999#,##")); "|";                                            '03-Vl_Aj_Bc     Valor Do Ajuste de Base de Calculo
                                    Print #1, TblConsM215("R1050CodAjBc"); "|";                                                                       '04-Cod_Aj_Bc    Tabela 4.3.18
                                    Print #1, MNull(TblConsM215("R1050_Processo")); "|";                                                              '05-Num_Doc-Processo
                                    Print #1, MNull(TblConsM215("R1050_Descr_Aj_Bc")); "|";                                                           '06-Descr_Aj_Bc
                                    Print #1, Format(TblConsM215("DtRef"), "DDMMYYYY"); "|";                                                          '07-Dt_Ref
                                    Print #1, MNull(TblConsM215("R1050_Conta")); "|";                                                                 '08-Cod_Cta
                                    Print #1, PFormat(TblConsM215("CnpjEstabel"), " {##############}"); "|";                                          '09-Cnpj
                                    Print #1, MNull(TblConsM215("R1050_Info_Compl")); "|"                                                             '10-Info_ComPl
                                    '*********************************************************************************************
                                    SQL = " SELECT *" + Chr(13)
                                    SQL = SQL + " FROM   (" + Chr(13)
                                    SQL = SQL + "       SELECT" + Chr(13)
                                    SQL = SQL + "       IndAj," + Chr(13)
                                    SQL = SQL + "       VlAj," + Chr(13)
                                    SQL = SQL + "       CodAj," + Chr(13)
                                    SQL = SQL + "       CstPis," + Chr(13)
                                    SQL = SQL + "       AliqPis," + Chr(13)
                                    SQL = SQL + "       Cod_Cta," + Chr(13)
                                    SQL = SQL + "       ContaContabil," + Chr(13)
                                    SQL = SQL + "       NumDoc," + Chr(13)
                                    SQL = SQL + "       DescRaj," + Chr(13)
                                    SQL = SQL + "       DtRef," + Chr(13)
                                    SQL = SQL + "       Info_Compl" + Chr(13)
                                    SQL = SQL + "       FROM   LivSpedPisCofinsM220" + Chr(13)
                                    SQL = SQL + "       WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                                    SQL = SQL + "       AND   TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                                    SQL = SQL + "       AND   CodCont = " + MSqlStr(TblConsM210("CodCont")) + Chr(13)
                                    SQL = SQL + " )" + Chr(13)
                                    Set TblConsM220 = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsM220.EOF) Then
                                        TblConsM220.MoveFirst
                                        While Not (TblConsM220.EOF)
                                            Print #1, "|";
                                            Print #1, "M220"; "|";                                                                                    '01-Tipo
                                            Print #1, MNull(TblConsM220("IndAj")); "|";                                                               '02-IndAj
                                            Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                      '03-VlAj
                                            Print #1, PFormat(TblConsM220("CodAj"), "##"); "|";                                                       '04-CodAj
                                            Print #1, MNull(TblConsM220("NumDoc")); "|";                                                              '05-NumDoc
                                            Print #1, MNull(TblConsM220("DescRaj")); "|";                                                             '06-DescrAj
                                            Print #1, Trim(Format(TblConsM220("DtRef"), "DDMMYYYY")); "|"                                             '07-DtRef
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            RM = RM + 1
                                            RM220 = RM220 + 1
                                            R9999 = R9999 + 1
                                            AnalisaLinha
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            If CDate(TxtDataInicio) >= CDate("01/10/2015") Then
                                                Print #1, "|";
                                                Print #1, "M225"; "|";                                                                                '01-Tipo
                                                Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                  '02-deT_Valor_Aj
                                                Print #1, MNull(TblConsM220("CstPis")); "|";                                                          '03-Cst_Pis
                                                Print #1, Trim(PFormat(TblConsM220("VlAj"), "9999999999#,##")); "|";                                  '04-deT_Bc_Cred
                                                Print #1, Trim(PFormat(TblConsM220("AliqPis"), "99#,##")); "|";                                       '05-deT_Aliq
                                                Print #1, Format(TblConsM220("DtRef"), "DDMMYYYY"); "|";                                              '06-Dt_Oper_Aj
                                                Print #1, MNull(TblConsM220("DescRaj")); "|";                                                         '07-Desc_Aj
                                                If MNull(TblConsM220("ContaContabil")) = "" Then
                                                    Conta = TblConsM220("Cod_Cta")
                                                Else
                                                    Conta = TblConsM220("ContaContabil")
                                                End If
                                                Print #1, Conta; "|";                                                                                 '08-ContaContabil
                                                Print #1, MNull(TblConsM220("Info_Compl")); "|"                                                       '09-Info_ComPl
                                                RM = RM + 1
                                                RM225 = RM225 + 1
                                                R9999 = R9999 + 1
                                                AnalisaLinha
                                            End If
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            TblConsM220.MoveNext
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                        Wend
                                    End If
                                    '*********************************************************************************************
                                    TblConsM215.MoveNext
                                    RM = RM + 1
                                    RM215 = RM215 + 1
                                    R9999 = R9999 + 1
                                    AnalisaLinha
                                    '*********************************************************************************************
                                Wend
                            End If
                            Set TblConsM215 = Nothing
1500
                        End If
                    End If
                    '*************************************************************************************************************
                    TblConsM210.MoveNext
                    '*************************************************************************************************************
                Wend
            End If
            Set TblConsM210 = Nothing
            '*********************************************************************************************************************
            TblConsM200.MoveNext
            '*********************************************************************************************************************
        Wend
    End If
    Set TblConsM200 = Nothing
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_M400()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO M400 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M400 "
    LblMns.Caption = "M400-Credito de Pis": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " NVL(TRIM(Conta400),ContaContabil400) As Conta400," + Chr(13)
        SQL = SQL + " NVL(TRIM(Conta410),ContaContabil410) As Conta410" + Chr(13)
        SQL = SQL + " FROM  LivPisCofinsCtaContM"
    End If
    If UsuarioBanco = "PG" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ContaContabil400 As Conta400," + Chr(13)
        SQL = SQL + " ContaContabil410 As Conta410" + Chr(13)
        SQL = SQL + " FROM  LivPisCofinsCtaContM"
    End If
    Set TblConsM400Cta = AbreTabela.SqlSELECT(SQL)
    Conta400 = TblConsM400Cta("Conta400")
    Conta410 = TblConsM400Cta("Conta410")
    Set TblConsM400Cta = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsM400" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsM400 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM400.EOF) Then
        TblConsM400.MoveFirst
        While Not (TblConsM400.EOF)
            Print #1, "|";
            Print #1, "M400"; "|";                                                                                              '01-TIPO
            Print #1, MNull(TblConsM400("CstPis")); "|";                                                                        '02-CstPis
            Print #1, Trim(PFormat(TblConsM400("VlTotRec"), "9999999999#,##")); "|";                                            '03-VlTotRec
            Print #1, Conta400; "|";                                                                                            '04-CONTACONTABIL
            Print #1, MNull(TblConsM400("DescCompl")); "|"                                                                      '05-DescCompl
            '****************************************************************************************************************************
            RM = RM + 1
            RM400 = RM400 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            SQL = " SELECT * FROM LivSpedPisCofinsM410" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM400("Registro"))
            Set TblConsM410 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM410.EOF) Then
               TblConsM410.MoveFirst
               While Not (TblConsM410.EOF)
                    Print #1, "|";
                    Print #1, "M410"; "|";                                                                                      '01-TIPO
                    Print #1, MNull(TblConsM410("NatRec")); "|";                                                                '02-NatRec
                    Print #1, Trim(PFormat(TblConsM410("VlRec"), "9999999999#,##")); "|";                                       '03-VlRec
                    Print #1, Conta410; "|";                                                                                    '04-CONTACONTABIL
                    Print #1, MNull(TblConsM410("DescCompl")); "|"                                                              '05-DescCompl
                    '****************************************************************************************************************************
                    TblConsM410.MoveNext
                    RM = RM + 1
                    RM410 = RM410 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
               Wend
            End If
            Set TblConsM410 = Nothing
            '****************************************************************************************************************************
            TblConsM400.MoveNext
        Wend
    End If
    Set TblConsM400 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M500()
    '***************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '***************************************************************************************************************************
    '********************************************* REGISTRO M500 ***************************************************************
    '***************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M500 "
    LblMns.Caption = "M500-Credito de Cofins": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND VlBcCofins> = 0" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM500.EOF) Then
        TblConsM500.MoveFirst
        While Not (TblConsM500.EOF)
            Print #1, "|";
            Print #1, "M500"; "|";                                                                                                '01-TIPO
            Print #1, MNull(TblConsM500("CodCred")); "|";                                                                         '02-CODCRED
            Print #1, MNull(TblConsM500("IndCredOri")); "|";                                                                      '03-INDCREDORI
            Print #1, Trim(PFormat(TblConsM500("VlBcCofins"), "9999999999#,##")); "|";                                            '04-VLBCCofins
            Print #1, Trim(PFormat(TblConsM500("AliqCofins"), "9#,####")); "|";                                                   '05-ALIQCofins
            Print #1, Trim(PFormat(TblConsM500("QuantBcCofins"), "9999999999#,##")); "|";                                         '06-QUANTBCCofins
            If MVal(TblConsM500("AliqCofinsQuant")) <> 0 Then
                Print #1, Trim(PFormat(TblConsM500("AliqCofinsQuant"), "9999999999#,##")); "|";                                   '07-ALIQCofinsQUANT
            Else
                Print #1, "|";
            End If
            Print #1, Trim(PFormat(TblConsM500("VlCred"), "9999999999#,##")); "|";                                                '08-VLCRED
            Print #1, Trim(PFormat(TblConsM500("VlAjusAcres"), "9999999999#,##")); "|";                                           '09-VLAJUSACRES
            Print #1, Trim(PFormat(TblConsM500("VlAjusReduc"), "9999999999#,##")); "|";                                           '10-VLAJUSREDUC
            Print #1, Trim(PFormat(TblConsM500("VlCredDif"), "9999999999#,##")); "|";                                             '11-VLCREDDIF
            Print #1, Trim(PFormat(TblConsM500("VlCredDisp"), "9999999999#,##")); "|";                                            '12-VLCREDDISP
            If (MVal(TblConsM500("VlBcCofins")) = 0 And MVal(TblConsM500("QuantBcCofins")) = 0 And _
                MVal(TblConsM500("AliqCofinsQuant")) = 0 And MVal(TblConsM500("VlCred")) = 0 And _
                MVal(TblConsM500("VlAjusAcres")) = 0 And MVal(TblConsM500("VlAjusReduc")) = 0 And _
                MVal(TblConsM500("VlCredDif")) = 0 And MVal(TblConsM500("VlCredDisp")) = 0 And _
                MVal(TblConsM500("VlCredDesc")) = 0 And MVal(TblConsM500("SldCred")) = 0) Then
                Print #1, "0"; "|";                                                                                               '13-INDDESCCRED
            Else
                Print #1, MNull(TblConsM500("IndDescCred")); "|";                                                                 '13-INDDESCCRED
            End If
            Print #1, Trim(PFormat(TblConsM500("VlCredDesc"), "9999999999#,##")); "|";                                            '14-VLCREDDESC
            Print #1, Trim(PFormat(TblConsM500("SldCred"), "9999999999#,##")); "|"                                                '15-SLDCRED
            '********************************************************************************************************************
            RM = RM + 1
            RM500 = RM500 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT   * FROM LivSpedPisCofinsM505" + Chr(13)
            SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
            SQL = SQL + " AND Registro = " + MSqlStr(TblConsM500("Registro")) + Chr(13)
            Set TblConsM505 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM505.EOF) Then
                '****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO M505 "
                LblMns.Caption = "M505-Detalhamento do Credito": DoEvents
                '****************************************************************************************************************
                TblConsM505.MoveFirst
                While Not (TblConsM505.EOF)
                    Print #1, "|";
                    Print #1, "M505"; "|";                                                                                         '01-TIPO
                    Print #1, MNull(TblConsM505("NatBcCred")); "|";                                                                '02-NATBCCRED
                    Print #1, MNull(TblConsM505("CstCofins")); "|";                                                                '03-CSTCofins
                    Print #1, Trim(PFormat(TblConsM505("VlBcCofinsTot"), "9999999999#,##")); "|";                                  '04-VLBCCofinsTOT
                    Print #1, Trim(PFormat(TblConsM505("VlBcCofinsCum"), "9999999999#,##")); "|";                                  '05-VLBCCofinsCUM
                    Print #1, Trim(PFormat(TblConsM505("VlBcCofinsNc"), "9999999999#,##")); "|";                                   '06-VLBCCofinsNC
                    Print #1, Trim(PFormat(TblConsM505("VlBcCofins"), "9999999999#,##")); "|";                                     '07-VLBCCofins
                    If MVal(TblConsM505("QuantBcCofinsTot")) <> 0 Then
                       Print #1, Trim(PFormat(TblConsM505("QuantBcCofinsTot"), "9999999999#,##")); "|";                            '08-QUANTBCCofinsTOT
                    Else
                       Print #1, "|";
                    End If
                    Print #1, Trim(PFormat(TblConsM505("QuantBcCofins"), "9999999999#,##")); "|";                                  '09-QUANTBCCofins
                    Print #1, MNull(TblConsM505("DescCred")); "|"                                                                  '10-DESCCRED
                   '****************************************************************************************************************************
                   RM = RM + 1
                   RM505 = RM505 + 1
                   R9999 = R9999 + 1
                   AnalisaLinha
                   '****************************************************************************************************************************
                   TblConsM505.MoveNext
               Wend
            End If
            Set TblConsM505 = Nothing
            '****************************************************************************************************************************
            SQL = " SELECT * FROM LivSpedPisCofinsM510" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM500("Registro"))
            SQL = SQL + " AND   CodCred = " + MSqlStr(MNull(TblConsM500("CodCred"))) + Chr(13)
            SQL = SQL + " AND   IndCredOri = " + MSqlStr(MNull(TblConsM500("IndCredOri"))) + Chr(13)
            Set TblConsM510 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM510.EOF) Then
               TblConsM510.MoveFirst
               While Not (TblConsM510.EOF)
                    Print #1, "|";
                    Print #1, "M510"; "|";                                                                                     '01-TIPO
                    Print #1, MNull(TblConsM510("IndAj")); "|";                                                                '02-INDAJ
                    Print #1, Trim(PFormat(TblConsM510("VlAj"), "9999999999#,##")); "|";                                       '03-VLAJ
                    Print #1, PFormat(TblConsM510("CodAj"), "##"); "|";                                                        '04-CODAJ
                    Print #1, MNull(TblConsM510("NumDoc")); "|";                                                               '05-NUMDOC
                    Print #1, MNull(TblConsM510("DescRaj")); "|";                                                              '06-DESCRAJ
                    Print #1, Format(TblConsM510("DtRef"), "DDMMYYYY"); "|"                                                    '07-DTREF
                    RM = RM + 1
                    RM510 = RM510 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    Print #1, "|";
                    Print #1, "M515"; "|";                                                                                     '01-TIPO
                    Print #1, Trim(PFormat(TblConsM510("VlAj"), "9999999999#,##")); "|";                                       '02-DET_VALOR_AJ
                    Print #1, MNull(TblConsM510("CstCofins")); "|";                                                               '03-CST_Cofins
                    Print #1, Trim(PFormat(TblConsM510("VlAj"), "9999999999#,##")); "|";                                       '04-DET_BC_CRED
                    Print #1, Trim(PFormat(TblConsM510("AliqCofins"), "99#,##")); "|";                                            '05-DET_ALIQ
                    Print #1, Format(TblConsM510("DtRef"), "DDMMYYYY"); "|";                                                   '06-DT_OPER_AJ
                    Print #1, MNull(TblConsM510("DescRaj")); "|";                                                              '07-DESC_AJ
                    If MNull(TblConsM510("ContaContabil")) = "" Then
                        Conta = TblConsM510("Cod_Cta")
                    Else
                        Conta = TblConsM510("ContaContabil")
                    End If
                    Print #1, Conta; "|";                                                                                      '08-ContaContabil
                    Print #1, MNull(TblConsM510("Info_Compl")); "|"                                                            '09-INFO_COMPL
                    RM = RM + 1
                    RM515 = RM515 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    TblConsM510.MoveNext
               Wend
            End If
            Set TblConsM510 = Nothing
            '****************************************************************************************************************************
            TblConsM500.MoveNext
        Wend
    End If
    Set TblConsM500 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M600()
   '****************************************************************************************************************************
    Dim ProcDescIcms As Boolean
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(TxtDataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       ProcDescIcms = True
    Else
       ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '***************************************************************************************************************************
    '*****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '*****************************************************************************************************************************
    '********************************************* REGISTRO M600 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M600 "
    LblMns.Caption = "M600-Credito de Cofins": DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM   LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblConsM600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM600.EOF) Then
        TblConsM600.MoveFirst
        While Not (TblConsM600.EOF)
            Print #1, "|";
            Print #1, "M600"; "|";                                                                                                                    '01-Tipo
            Print #1, Trim(PFormat(TblConsM600("VlTotContNcper"), "9999999999#,##")); "|";                                                            '02-VlTotContNcper
            Print #1, Trim(PFormat(TblConsM600("VlTotCredDesc"), "9999999999#,##")); "|";                                                             '03-VlTOTCredDesc
            Print #1, Trim(PFormat(TblConsM600("VlTotCredDescAnt"), "9999999999#,##")); "|";                                                          '04-VlTOTCredDescANT
            Print #1, Trim(PFormat(TblConsM600("VlTotContNcdev"), "9999999999#,##")); "|";                                                            '05-VlTotContNcdeV
            Print #1, Trim(PFormat(TblConsM600("VlRetNc"), "9999999999#,##")); "|";                                                                   '06-VlrEtnc
            Print #1, Trim(PFormat(TblConsM600("VlOutDedNc"), "9999999999#,##")); "|";                                                                '07-VlOutdeDnc
            Print #1, Trim(PFormat(TblConsM600("VlContNcRec"), "9999999999#,##")); "|";                                                               '08-VlContNcRec
            Print #1, Trim(PFormat(TblConsM600("VlTotContCumper"), "9999999999#,##")); "|";                                                           '09-VlTotContCumper
            Print #1, Trim(PFormat(TblConsM600("VlRetCum"), "9999999999#,##")); "|";                                                                  '10-VlrEtcum
            Print #1, Trim(PFormat(TblConsM600("VlOutDedCum"), "9999999999#,##")); "|";                                                               '11-VlOutdeDCUm
            Print #1, Trim(PFormat(TblConsM600("VlContCumRec"), "9999999999#,##")); "|";                                                              '12-VlContCumRec
            Print #1, Trim(PFormat(TblConsM600("VlTotContRec"), "9999999999#,##")); "|"                                                              '13-VlTotContRec
            '*********************************************************************************************************************
            RM = RM + 1
            RM600 = RM600 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            If CDate(TblWorkEmp("Data")) >= CDate("01/01/2014") Then
                If MVal(TblConsM600("VlContNcRec")) <> 0 Then
                    Print #1, "|";
                    Print #1, "M605"; "|";                                                                                                            '01-Tipo
                    Print #1, "08"; "|";                                                                                                              '02-Num_Campo
                    Print #1, MNull(TblConsLivEmpresa("DctfCofins")); "|";                                                                            '03-Cod_Rec
                    Print #1, Trim(PFormat(TblConsM600("VlContNcRec"), "9999999999#,##")); "|"                                                        '04-Vl_Debito
                    RM = RM + 1
                    RM605 = RM605 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
                If MVal(TblConsM600("VlContCumRec")) <> 0 Then
                    Print #1, "|";
                    Print #1, "M605"; "|";                                                                                                            '01-Tipo
                    Print #1, "12"; "|";                                                                                                              '02-Num_Campo
                    Print #1, MNull(TblConsLivEmpresa("DctfCofins")); "|";                                                                            '03-Cod_Rec
                    Print #1, Trim(PFormat(TblConsM600("VlContCumRec"), "9999999999#,##")); "|"                                                       '04-Vl_Debito
                    RM = RM + 1
                    RM605 = RM605 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
            End If
            '*********************************************************************************************************************
            SQL = " SELECT * FROM   LivSpedPisCofinsM610" + Chr(13)
            SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " ORDER BY CodCont,Registro " + Chr(13)
            Set TblConsM610 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM610.EOF) Then
                '*****************************************************************************************************************
                Me.Caption = "Processando : REGISTRO M610 "
                LblMns.Caption = "M610-Detalhamento do Credito": DoEvents
                '*****************************************************************************************************************
                TblConsM610.MoveFirst
                '*****************************************************************************************************************
                While Not (TblConsM610.EOF)
                    Print #1, "|";
                    Print #1, "M610"; "|";                                                                                                            '01-Tipo
                    Print #1, MNull(TblConsM610("CodCont")); "|";                                                                                     '02-CodCont
                    Print #1, Trim(PFormat(TblConsM610("VlRecBrt"), "9999999999#,##")); "|";                                                          '03-VlrEcBrt
                    Print #1, Trim(PFormat(TblConsM610("VlBcCont"), "9999999999#,##")); "|";                                                          '04-VlBcCont
                    Print #1, Trim(PFormat(TblConsM610("VlAjusAcresBcCofins"), "9999999999#,##")); "|";                                               '05-Vl_Ajus_Acres_Bc_Cofins
                    Print #1, Trim(PFormat(TblConsM610("VlAjusReducBcCofins"), "9999999999#,##")); "|";                                               '06-Vl_Ajus_Reduc_Bc_Cofins
                    Print #1, Trim(PFormat(TblConsM610("VlBContAjus"), "9999999999#,##")); "|";                                                       '07-Vl_Bc_Cont_Ajus
                    Print #1, Trim(PFormat(TblConsM610("AliqCofins"), "99#,####")); "|";                                                              '08-AliqCofins
                    Print #1, Trim(PFormat(TblConsM610("QuantBcCofins"), "9999999999#,##")); "|";                                                     '09-QuantBcCofins
                    If MVal(TblConsM610("AliqCofinsQuant")) <> 0 Then
                        Print #1, Trim(PFormat(TblConsM610("AliqCofinsQuant"), "9999999999#,##")); "|";                                               '10-AliqPisQuant
                    Else
                        Print #1, "|";
                    End If
                    Print #1, Trim(PFormat(TblConsM610("VlContApur"), "9999999999#,##")); "|";                                                        '11-VlContaPur
                    Print #1, Trim(PFormat(TblConsM610("VlAjusAcres"), "9999999999#,##")); "|";                                                       '12-VlAjusAcres
                    Print #1, Trim(PFormat(TblConsM610("VlAjusReduc"), "9999999999#,##")); "|";                                                       '13-VlAjusReduc
                    Print #1, Trim(PFormat(TblConsM610("VlContDifer"), "9999999999#,##")); "|";                                                       '14-VlContDIFEr
                    Print #1, Trim(PFormat(TblConsM610("VlContDiferAnt"), "9999999999#,##")); "|";                                                    '15-VlContDIFErant
                    Print #1, Trim(PFormat(TblConsM610("VlContPer"), "9999999999#,##")); "|"                                                          '16-VlContPEr
                    '*************************************************************************************************************
                    RM = RM + 1
                    RM610 = RM610 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '*************************************************************************************************************
                    If LayOutPresumido = True And EmpresaUF = "MG" Then
                        '*********************************************************************************************************
                        SQL = " SELECT * FROM LivSpedPisCofinsM615Pr" + Chr(13)
                        SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " ORDER BY Registro,Sequencia" + Chr(13)
                        Set TblConsM615 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsM615.EOF) Then
                            '*****************************************************************************************************
                            TblConsM615.MoveFirst
                            '*****************************************************************************************************
                            While Not (TblConsM615.EOF)
                                '*************************************************************************************************
                                Print #1, "|";
                                Print #1, "M615"; "|";                                                                                            '01-Tipo
                                Print #1, MNull(TblConsM615("IndAjBc")); "|";                                                                     '02-Ind_Aj_Bc    0-Redução 1-Acréscimo
                                Print #1, Trim(PFormat(TblConsM615("VlAjBc"), "9999999999#,##")); "|";                                            '03-Vl_Aj_Bc     Valor Do Ajuste de Base de Calculo
                                Print #1, TblConsM615("CodAjbc"); "|";                                                                            '04-Cod_Aj_Bc    Tabela 4.3.18
                                Print #1, MNull(TblConsM615("Documento")); "|";                                                                   '05-Num_Doc-Processo
                                Print #1, MNull(TblConsM615("Descricao")); "|";                                                                   '06-Descr_Aj_Bc
                                Print #1, Format(TblConsM615("DtRef"), "DDMMYYYY"); "|";                                                          '07-Dt_Ref
                                Print #1, MNull(TblConsM615("Conta")); "|";                                                                       '08-Cod_Cta
                                Print #1, PFormat(TblConsM615("CnpjEstabel"), " {##############}"); "|";                                          '09-Cnpj
                                Print #1, MNull(TblConsM615("Info_ComPl")); "|"                                                                   '10-Info_ComPl
                                '*************************************************************************************************
                                RM = RM + 1
                                RM615 = RM615 + 1
                                R9999 = R9999 + 1
                                AnalisaLinha
                                '*************************************************************************************************
                                TblConsM615.MoveNext
                                '*************************************************************************************************
                            Wend
                            '*****************************************************************************************************
                        End If
                        Set TblConsM615 = Nothing
                        '*********************************************************************************************************
                        'SQL = " SELECT *" + Chr(13)
                        'SQL = SQL + " FROM   (" + Chr(13)
                        'SQL = SQL + "       SELECT" + Chr(13)
                        'SQL = SQL + "       IndAj," + Chr(13)
                        'SQL = SQL + "       VlAj," + Chr(13)
                        'SQL = SQL + "       CodAj," + Chr(13)
                        'SQL = SQL + "       CstCofins," + Chr(13)
                        'SQL = SQL + "       AliqCofins," + Chr(13)
                        'SQL = SQL + "       Cod_Cta," + Chr(13)
                        'SQL = SQL + "       ContaContabil," + Chr(13)
                        'SQL = SQL + "       NumDoc," + Chr(13)
                        'SQL = SQL + "       DescRaj," + Chr(13)
                        'SQL = SQL + "       DtRef," + Chr(13)
                        'SQL = SQL + "       Info_Compl" + Chr(13)
                        'SQL = SQL + "       FROM   LivSpedPisCofinsM620" + Chr(13)
                        'SQL = SQL + "       WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        'SQL = SQL + "       AND   TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                        'SQL = SQL + "       AND   CodCont = " + MSqlStr(TblConsM610("CodCont")) + Chr(13)
                        'SQL = SQL + " )" + Chr(13)
                        'Set TblConsM620 = AbreTabela.SqlSELECT(SQL)
                        'If Not (TblConsM620.EOF) Then
                        '    TblConsM620.MoveFirst
                        '    While Not (TblConsM620.EOF)
                        '        Print #1, "|";
                        '        Print #1, "M620"; "|";                                                                                                '01-Tipo
                        '        Print #1, MNull(TblConsM620("IndAj")); "|";                                                                           '02-IndAj
                        '        Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                                  '03-VlAj
                        '        Print #1, PFormat(TblConsM620("CodAj"), "##"); "|";                                                                   '04-CodAj
                        '        Print #1, MNull(TblConsM620("NumDoc")); "|";                                                                          '05-NumDoc
                        '        Print #1, MNull(TblConsM620("DescRaj")); "|";                                                                         '06-DescrAj
                        '        Print #1, Trim(Format(TblConsM620("DtRef"), "DDMMYYYY")); "|"                                                         '07-DtRef
                        '        '*************************************************************************************************
                        '        RM = RM + 1
                        '        RM620 = RM620 + 1
                        '        R9999 = R9999 + 1
                        '        AnalisaLinha
                        '        '*************************************************************************************************
                        '        If CDate(TxtDataInicio) >= CDate("01/10/2015") Then
                        '            Print #1, "|";
                        '            Print #1, "M625"; "|";                                                                                            '01-Tipo
                        '            Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                              '02-deT_Valor_Aj
                        '            Print #1, MNull(TblConsM620("CstCofins")); "|";                                                                   '03-Cst_Cofins
                        '            Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                              '04-deT_Bc_Cred
                        '            Print #1, Trim(PFormat(TblConsM620("AliqCofins"), "99#,##")); "|";                                                '05-deT_Aliq
                        '            Print #1, Format(TblConsM620("DtRef"), "DDMMYYYY"); "|";                                                          '06-Dt_Oper_Aj
                        '            Print #1, MNull(TblConsM620("DescRaj")); "|";                                                                     '07-Desc_Aj
                        '            If MNull(TblConsM620("ContaContabil")) = "" Then
                        '                Conta = TblConsM620("Cod_Cta")
                        '            Else
                        '                Conta = TblConsM620("ContaContabil")
                        '            End If
                        '            Print #1, Conta; "|";                                                                                             '08-ContaContabil
                        '            Print #1, MNull(TblConsM620("Info_Compl")); "|"                                                                   '09-Info_ComPl
                        '            RM = RM + 1
                        '            RM625 = RM625 + 1
                        '            R9999 = R9999 + 1
                        '            AnalisaLinha
                        '        End If
                        '        '*************************************************************************************************
                        '        TblConsM620.MoveNext
                        '        '*************************************************************************************************
                        '    Wend
                        'End If
                    Else
                        If (EmpresaUF = "RS" And ProcDescIcms = True) Or (MNull(TblConsM610("CodCont")) = "01" And ProcDescIcms = False) Then
                        If EmpresaUF = "RS" And ReduzIcmsM210 = 0 Then GoTo 1500
                            SQL = " SELECT * FROM   LivSpedPisCofinsM615" + Chr(13)
                            SQL = SQL + " WHERE TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                            SQL = SQL + " ORDER BY Registro" + Chr(13)
                            Set TblConsM615 = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsM615.EOF) Then
                                '*************************************************************************************************
                                TblConsM615.MoveFirst
                                '*************************************************************************************************
                                While Not (TblConsM615.EOF)
                                    Print #1, "|";
                                    Print #1, "M615"; "|";                                                                                            '01-Tipo
                                    Print #1, MNull(TblConsM615("IndAjBc")); "|";                                                                     '02-Ind_Aj_Bc    0-Redução 1-ACRéscimo
                                    Print #1, Trim(PFormat(TblConsM615("VlAjBc"), "9999999999#,##")); "|";                                            '03-Vl_Aj_Bc     Valor Do Ajuste de Base de Calculo
                                    Print #1, TblConsM615("R1050CodAjBc"); "|";                                                                       '04-Cod_Aj_Bc    Tabela 4.3.18
                                    Print #1, MNull(TblConsM615("R1050_Processo")); "|";                                                              '05-Num_Doc-Processo
                                    Print #1, MNull(TblConsM615("R1050_Descr_Aj_Bc")); "|";                                                           '06-Descr_Aj_Bc
                                    Print #1, Format(TblConsM615("DtRef"), "DDMMYYYY"); "|";                                                          '07-Dt_Ref
                                    Print #1, MNull(TblConsM615("R1050_Conta")); "|";                                                                 '08-Cod_Cta
                                    Print #1, PFormat(TblConsM615("CnpjEstabel"), " {##############}"); "|";                                          '09-Cnpj
                                    Print #1, MNull(TblConsM615("R1050_Info_Compl")); "|"                                                             '10-Info_ComPl
                                    '*********************************************************************************************
                                    SQL = " SELECT *" + Chr(13)
                                    SQL = SQL + " FROM   (" + Chr(13)
                                    SQL = SQL + "       SELECT" + Chr(13)
                                    SQL = SQL + "       IndAj," + Chr(13)
                                    SQL = SQL + "       VlAj," + Chr(13)
                                    SQL = SQL + "       CodAj," + Chr(13)
                                    SQL = SQL + "       CstCofins," + Chr(13)
                                    SQL = SQL + "       AliqCofins," + Chr(13)
                                    SQL = SQL + "       Cod_Cta," + Chr(13)
                                    SQL = SQL + "       ContaContabil," + Chr(13)
                                    SQL = SQL + "       NumDoc," + Chr(13)
                                    SQL = SQL + "       DescRaj," + Chr(13)
                                    SQL = SQL + "       DtRef," + Chr(13)
                                    SQL = SQL + "       Info_Compl" + Chr(13)
                                    SQL = SQL + "       FROM   LivSpedPisCofinsM620" + Chr(13)
                                    SQL = SQL + "       WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                                    SQL = SQL + "       AND   TO_CHAR (Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
                                    SQL = SQL + "       AND   CodCont = " + MSqlStr(TblConsM610("CodCont")) + Chr(13)
                                    SQL = SQL + " )" + Chr(13)
                                    Set TblConsM620 = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsM620.EOF) Then
                                        TblConsM620.MoveFirst
                                        While Not (TblConsM620.EOF)
                                            Print #1, "|";
                                            Print #1, "M620"; "|";                                                                                    '01-Tipo
                                            Print #1, MNull(TblConsM620("IndAj")); "|";                                                               '02-IndAj
                                            Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                      '03-VlAj
                                            Print #1, PFormat(TblConsM620("CodAj"), "##"); "|";                                                       '04-CodAj
                                            Print #1, MNull(TblConsM620("NumDoc")); "|";                                                              '05-NumDoc
                                            Print #1, MNull(TblConsM620("DescRaj")); "|";                                                             '06-DescrAj
                                            Print #1, Trim(Format(TblConsM620("DtRef"), "DDMMYYYY")); "|"                                             '07-DtRef
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            RM = RM + 1
                                            RM620 = RM620 + 1
                                            R9999 = R9999 + 1
                                            AnalisaLinha
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            If CDate(TxtDataInicio) >= CDate("01/10/2015") Then
                                                Print #1, "|";
                                                Print #1, "M625"; "|";                                                                                '01-Tipo
                                                Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                  '02-deT_Valor_Aj
                                                Print #1, MNull(TblConsM620("CstCofins")); "|";                                                       '03-Cst_Cofins
                                                Print #1, Trim(PFormat(TblConsM620("VlAj"), "9999999999#,##")); "|";                                  '04-deT_Bc_Cred
                                                Print #1, Trim(PFormat(TblConsM620("AliqCofins"), "99#,##")); "|";                                    '05-deT_Aliq
                                                Print #1, Format(TblConsM620("DtRef"), "DDMMYYYY"); "|";                                              '06-Dt_Oper_Aj
                                                Print #1, MNull(TblConsM620("DescRaj")); "|";                                                         '07-Desc_Aj
                                                If MNull(TblConsM620("ContaContabil")) = "" Then
                                                    Conta = TblConsM620("Cod_Cta")
                                                Else
                                                    Conta = TblConsM620("ContaContabil")
                                                End If
                                                Print #1, Conta; "|";                                                                                 '08-ContaContabil
                                                Print #1, MNull(TblConsM620("Info_Compl")); "|"                                                       '09-Info_ComPl
                                                RM = RM + 1
                                                RM625 = RM625 + 1
                                                R9999 = R9999 + 1
                                                AnalisaLinha
                                            End If
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            TblConsM620.MoveNext
                                            '*************************************************************************************
                                            '*************************************************************************************
                                            '*************************************************************************************
                                        Wend
                                    End If
                                    '*********************************************************************************************
                                    TblConsM615.MoveNext
                                    RM = RM + 1
                                    RM615 = RM615 + 1
                                    R9999 = R9999 + 1
                                    AnalisaLinha
                                    '*********************************************************************************************
                                Wend
                            End If
                            Set TblConsM615 = Nothing
1500
                        End If
                    End If
                    '*************************************************************************************************************
                    TblConsM610.MoveNext
                    '*************************************************************************************************************
                Wend
            End If
            Set TblConsM610 = Nothing
            '*********************************************************************************************************************
            TblConsM600.MoveNext
            '*********************************************************************************************************************
        Wend
    End If
    Set TblConsM600 = Nothing
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_M800()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO M800 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M800 "
    LblMns.Caption = "M800-Credito de Cofins": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " NVL(TRIM(Conta800),ContaContabil800) As Conta800," + Chr(13)
        SQL = SQL + " NVL(TRIM(Conta810),ContaContabil810) As Conta810" + Chr(13)
        SQL = SQL + " FROM  LivPisCofinsCtaContM"
    End If
    If UsuarioBanco = "PG" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ContaContabil800 As Conta800," + Chr(13)
        SQL = SQL + " ContaContabil810 As Conta810" + Chr(13)
        SQL = SQL + " FROM  LivPisCofinsCtaContM"
    End If
    Set TblConsM800Cta = AbreTabela.SqlSELECT(SQL)
    Conta800 = TblConsM800Cta("Conta800")
    Conta810 = TblConsM800Cta("Conta810")
    Set TblConsM800Cta = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsM800 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM800.EOF) Then
        TblConsM800.MoveFirst
        While Not (TblConsM800.EOF)
            Print #1, "|";
            Print #1, "M800"; "|";                                                                                              '01-TIPO
            Print #1, MNull(TblConsM800("CstCofins")); "|";                                                                     '02-CstCofins
            Print #1, Trim(PFormat(TblConsM800("VlTotRec"), "9999999999#,##")); "|";                                            '03-VlTotRec
            Print #1, Conta800; "|";                                                                                            '04-CodCta
            Print #1, MNull(TblConsM800("DescCompl")); "|"                                                                      '05-DescCompl
            '****************************************************************************************************************************
            RM = RM + 1
            RM800 = RM800 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            SQL = " SELECT * FROM LivSpedPisCofinsM810" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM800("Registro"))
            Set TblConsM810 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM810.EOF) Then
               TblConsM810.MoveFirst
               While Not (TblConsM810.EOF)
                    Print #1, "|";
                    Print #1, "M810"; "|";                                                                                      '01-TIPO
                    Print #1, MNull(TblConsM810("NatRec")); "|";                                                                '02-NatRec
                    Print #1, Trim(PFormat(TblConsM810("VlRec"), "9999999999#,##")); "|";                                       '03-VlRec
                    Print #1, Conta810; "|";                                                                                    '04-CodCta
                    Print #1, MNull(TblConsM810("DescCompl")); "|"                                                              '05-DescCompl
                    '****************************************************************************************************************************
                    TblConsM810.MoveNext
                    RM = RM + 1
                    RM810 = RM810 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
               Wend
            End If
            Set TblConsM810 = Nothing
            '****************************************************************************************************************************
            TblConsM800.MoveNext
        Wend
    End If
    Set TblConsM800 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M990"; "|";                                                                                                       '01-TIPO
    Print #1, CStr(RM); "|"                                                                                                      '02-QUANTIDADE BLOCO M
    '****************************************************************************************************************************
    RM990 = RM990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_1001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 1001 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT    COUNT(*) FROM LivSpedPisCofins1050" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons1050 = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    SQL = " SELECT    COUNT(*) FROM LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    (VlCredDescEfd<>0 OR SldCredFim<>0)" + Chr(13)
    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT    COUNT(*) FROM LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    (VlCredDescEfd<>0 OR SldCredFim<>0)" + Chr(13)
    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "1001"; "|";                                                                                                       'TIPO
    If TblCons1050(0) = 0 And TblCons1100(0) = 0 And TblCons1500(0) = 0 Then
        Print #1, "1"; "|"                                                                                                       '1 SEM MOVIMENTO
    Else
        Print #1, "0"; "|"                                                                                                       '0 MOVIMENTO
    End If
    Set TblCons1100 = Nothing
    Set TblCons1500 = Nothing
    '****************************************************************************************************************************
    R1 = R1 + 1
    R1001 = R1001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_1010()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 1010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando:REGISTRO 1010 "
    LblMns.Caption = "1010-Ação Judicial": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)"
    SQL = SQL + " FROM(" + Chr(13)
    SQL = SQL + "        SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM  VendaPedido" + Chr(13)
    SQL = SQL + "        WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "        AND   DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   Registro IN(SELECT Registro FROM VendaPedidoItem WHERE NVL(Pis,0)> 0)" + Chr(13)
    SQL = SQL + "        AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + "        AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT Registro" + Chr(13)
    SQL = SQL + "        FROM  VendaEcf" + Chr(13)
    SQL = SQL + "        WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "        AND   Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + "        AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + "        AND   Registro IN(SELECT Registro FROM VendaEcfCupomItem WHERE NVL(Pis,0)> 0)" + Chr(13)
    SQL = SQL + ")"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        SQL = " SELECT * FROM LivSpedPisCofinsC111" + Chr(13)
        SQL = SQL + " WHERE Inicio <=" + MSqlDat(TxtDataInicio) + Chr(13)
        SQL = SQL + " AND   Termino >=" + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        '************************************************************************************************************************
        Set TblCons1010 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1010.EOF) Then
            TblCons1010.MoveFirst
            While Not (TblCons1010.EOF)
                Print #1, "|";
                Print #1, "1010"; "|";                                                                                                                '01-Tipo
                Print #1, MNull(TblCons1010("Processo")); "|";                                                                                        '02-Num_Pro
                Print #1, MNull(TblCons1010("Secao")); "|";                                                                                           '03-Id_Sec_Jud
                Print #1, MNull(TblCons1010("Vara")); "|";                                                                                            '04-Vara
                Print #1, MNull(TblCons1010("Natureza")); "|";                                                                                        '05-Ind_Nat_Acao
                Print #1, MNull(TblCons1010("Resumo")); "|";                                                                                          '06-Desc_Dec_Jud
                Print #1, Format(TblCons1010("Sentenca"), "DDMMYYYY"); "|"                                                                            '07-Dt_Sent_Jud
                R1 = R1 + 1
                R1010 = R1010 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                TblCons1010.MoveNext
            Wend
        End If
        Set TblCons1010 = Nothing
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
End Sub
Private Sub Registro_1050()
    '****************************************************************************************************************************
    Dim ProcDescIcms As Boolean
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(TxtDataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       ProcDescIcms = True
    Else
       ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '***************************************************************************************************************************
    If EmpresaUF = "SP" Then ProcDescIcms = True
    '***************************************************************************************************************************
    If ProcDescIcms = False Then Exit Sub
    If EmpresaUF = "RS" And ReduzIcmsM210 = 0 Then Exit Sub
    '***************************************************************************************************************************
    '********************************************* REGISTRO 1050 ***************************************************************
    '***************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '***************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 1050 "
    LblMns.Caption = "1050-Ajuste Direto da Apuracao": DoEvents
    '***************************************************************************************************************************
    SQL = " SELECT * FROM   LivSpedPisCofins1050" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " ORDER BY Data,Registro" + Chr(13)
    '***************************************************************************************************************************
    Set TblCons1050 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1050.EOF) Then
        TblCons1050.MoveFirst
        While Not (TblCons1050.EOF)
            '*******************************************************************************************************************
            Print #1, "|";
            Print #1, "1050"; "|";                                                                                                                    '01-Tipo
            Print #1, Replace(MDataUlt(TxtDataTermino), "/", ""); "|";                                                                                '02-Data
            Print #1, TblCons1050("Ind_Aj_Bc"); "|";                                                                                                  '03-Ind_Aj_Bc
            Print #1, PFormat(TblCons1050("CnpjEstabel"), " {##############}"); "|";                                                                  '04-Cnpj Estabelecimento
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Tot"), "9999999999#,##")); "|";                                                                 '05-Vl_Aj_Tot
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst01"), "9999999999#,##")); "|";                                                               '06-Vl_Aj_Cst01
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst02"), "9999999999#,##")); "|";                                                               '07-Vl_Aj_Cst02
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst03"), "9999999999#,##")); "|";                                                               '08-Vl_Aj_Cst03
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst04"), "9999999999#,##")); "|";                                                               '09-Vl_Aj_Cst04
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst05"), "9999999999#,##")); "|";                                                               '10-Vl_Aj_Cst05
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst06"), "9999999999#,##")); "|";                                                               '11-Vl_Aj_Cst06
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst07"), "9999999999#,##")); "|";                                                               '12-Vl_Aj_Cst07
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst08"), "9999999999#,##")); "|";                                                               '13-Vl_Aj_Cst08
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst09"), "9999999999#,##")); "|";                                                               '14-Vl_Aj_Cst09
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst49"), "9999999999#,##")); "|";                                                               '15-Vl_Aj_Cst49
            Print #1, Trim(PFormat(TblCons1050("Vl_Aj_Cst99"), "9999999999#,##")); "|";                                                               '16-Vl_Aj_Cst99
            Print #1, TblCons1050("Ind_Aprop"); "|";                                                                                                  '17-Ind_Aprop   01-RefErente Ao Pis/Pasep E A Cofins
            Print #1, TblCons1050("Num_Rec"); "|";                                                                                                    '18-Num_Rec
            Print #1, MNull(TblCons1050("Info_Compl")); "|"                                                                                           '19-Info_ComPl
            '*******************************************************************************************************************
            R1 = R1 + 1
            R1050 = R1050 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons1050.MoveNext
            '*******************************************************************************************************************
        Wend
    End If
    '***************************************************************************************************************************
    Set TblCons1050 = Nothing
    '***************************************************************************************************************************
End Sub
Private Sub Registro_1100()
    '***************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '***************************************************************************************************************************
    '********************************************* REGISTRO 1100 ***************************************************************
    '***************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 1100 "
    LblMns.Caption = "1100-Créditos Fiscais-Pis": DoEvents
    '***************************************************************************************************************************
    SQL = " SELECT SUM(VlCredApu) AS VlCredApu" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
    VlCredApu = TblCons1100("VlCredApu")
    Set TblCons1100 = Nothing
    '***************************************************************************************************************************
    SQL = " SELECT * FROM   LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    (VlCredDescEfd<>0 OR SldCredFim<>0)" + Chr(13)
    SQL = SQL + " ORDER BY DataBaseCredito,CodCred" + Chr(13)
    '***************************************************************************************************************************
    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1100.EOF) Then
        TblCons1100.MoveFirst
        While Not (TblCons1100.EOF)
            If Apuracao = False Then
                '***************************************************************************************************************
                If TblCons1100("SldCredFim") > 0 Or (TblCons1100("VlCredDescEfd") <> 0 And TblCons1100("SldCredFim") = 0) Then
                    Print #1, "|";
                    Print #1, "1100"; "|";                                                                                                               '01-TIPO
                    Print #1, Format(TblCons1100("DataBaseCredito"), "MMYYYY"); "|";                                                                     '02-PERIODO
                    Print #1, MNull(PFormat(TblCons1100("OrigCred"), "##")); "|";                                                                        '03-INDICADOR DA ORIGEM DO CRÉDITO
                    Print #1, MNull(TblCons1100("CnpjSuc")); "|";                                                                                        '04-CNPJ
                    Print #1, MNull(TblCons1100("CodCred")); "|";                                                                                        '05-CODIGO DO TIPO DO CREDITO
                    Print #1, Trim(PFormat(TblCons1100("VlCredApu"), "9999999999#,##")); "|";                                                            '06-VALOR CREDITO APURADO
                    Print #1, Trim(PFormat(TblCons1100("VlCredExtApu"), "9999999999#,##")); "|";                                                         '07-VALOR CREDITO EXTEMPORANEO
                    Print #1, Trim(PFormat(TblCons1100("VlTotCredApu"), "9999999999#,##")); "|";                                                         '08-VALOR TOTAL CREDITO
                    Print #1, Trim(PFormat(TblCons1100("VlCredDescPaAnt"), "9999999999#,##")); "|";                                                      '09-VALOR CREDITO DESCONTO
                    Print #1, Trim(PFormat(TblCons1100("VlCredPerPaAnt"), "9999999999#,##")); "|";                                                       '10-VALOR CREDITO RESSARCIMENTO
                    Print #1, Trim(PFormat(TblCons1100("VlCredDCompPaAnt"), "9999999999#,##")); "|";                                                     '11-VALOR CREDITO DECLARAÇÃO COMPENSAÇÃO
                    Print #1, Trim(PFormat(TblCons1100("SdCredDispEfd"), "9999999999#,##")); "|";                                                        '12-SALDO CREDITO DISPONÍVEL
                    Print #1, Trim(PFormat(TblCons1100("VlCredDescEfd"), "9999999999#,##")); "|";                                                        '13-VALOR CREDITO DESCONTADO
                    Print #1, Trim(PFormat(TblCons1100("VlCredPerEfd"), "9999999999#,##")); "|";                                                         '14-VALOR CREDITO PEDIDO RESSARCIMENTO
                    Print #1, Trim(PFormat(TblCons1100("VlCredDCompEfd"), "9999999999#,##")); "|";                                                       '15-VALOR CREDITO UTILIZADO DECLAR.COMPENSAÇÃO
                    Print #1, Trim(PFormat(TblCons1100("VlCredTrans"), "9999999999#,##")); "|";                                                          '16-VALOR CREDITO TRANSF.CISÃO
                    Print #1, Trim(PFormat(TblCons1100("VlCredOut"), "9999999999#,##")); "|";                                                            '17-VALOR CREDITO OUTRAS
                    Print #1, Trim(PFormat(TblCons1100("SldCredFim"), "9999999999#,##")); "|"                                                            '18-SALDO CREDITO A UTILIZAR OP.FUTURA
                End If
            End If
            TblCons1100.MoveNext
            If Apuracao = False Then
                R1 = R1 + 1
                R1100 = R1100 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblCons1100 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1500()
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO 1500 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 1500 "
    LblMns.Caption = "1500-Créditos Fiscais-Cofins": DoEvents
    '***************************************************************************************************************************
    SQL = " SELECT SUM(VlCredApu) AS VlCredApu" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TxtDataTermino, "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
    VlCredApu = TblCons1500("VlCredApu")
    Set TblCons1500 = Nothing
    '***************************************************************************************************************************
    SQL = " SELECT * FROM   LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    (VlCredDescEfd<>0 OR SldCredFim<>0)" + Chr(13)
    SQL = SQL + " ORDER BY DataBaseCredito,CodCred" + Chr(13)
    '***************************************************************************************************************************
    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1500.EOF) Then
        TblCons1500.MoveFirst
        While Not (TblCons1500.EOF)
            If Apuracao = False Then
                '****************************************************************************************************************
                If TblCons1500("SldCredFim") > 0 Or (TblCons1500("VlCredDescEfd") <> 0 And TblCons1500("SldCredFim") = 0) Then
                    Print #1, "|";
                    Print #1, "1500"; "|";                                                                                                               '01-TIPO
                    Print #1, Format(TblCons1500("DataBaseCredito"), "MMYYYY"); "|";                                                                     '02-PERIODO
                    Print #1, MNull(PFormat(TblCons1500("OrigCred"), "##")); "|";                                                                        '03-INDICADOR DA ORIGEM DO CRÉDITO
                    Print #1, MNull(TblCons1500("CnpjSuc")); "|";                                                                                        '04-CNPJ
                    Print #1, MNull(TblCons1500("CodCred")); "|";                                                                                        '05-CODIGO DO TIPO DO CREDITO
                    Print #1, Trim(PFormat(TblCons1500("VlCredApu"), "9999999999#,##")); "|";                                                            '06-VALOR CREDITO APURADO
                    Print #1, Trim(PFormat(TblCons1500("VlCredExtApu"), "9999999999#,##")); "|";                                                         '07-VALOR CREDITO EXTEMPORANEO
                    Print #1, Trim(PFormat(TblCons1500("VlTotCredApu"), "9999999999#,##")); "|";                                                         '08-VALOR TOTAL CREDITO
                    Print #1, Trim(PFormat(TblCons1500("VlCredDescPaAnt"), "9999999999#,##")); "|";                                                      '09-VALOR CREDITO DESCONTO
                    Print #1, Trim(PFormat(TblCons1500("VlCredPerPaAnt"), "9999999999#,##")); "|";                                                       '10-VALOR CREDITO RESSARCIMENTO
                    Print #1, Trim(PFormat(TblCons1500("VlCredDCompPaAnt"), "9999999999#,##")); "|";                                                     '11-VALOR CREDITO DECLARAÇÃO COMPENSAÇÃO
                    Print #1, Trim(PFormat(TblCons1500("SdCredDispEfd"), "9999999999#,##")); "|";                                                        '12-SALDO CREDITO DISPONÍVEL
                    Print #1, Trim(PFormat(TblCons1500("VlCredDescEfd"), "9999999999#,##")); "|";                                                        '13-VALOR CREDITO DESCONTADO
                    Print #1, Trim(PFormat(TblCons1500("VlCredPerEfd"), "9999999999#,##")); "|";                                                         '14-VALOR CREDITO PEDIDO RESSARCIMENTO
                    Print #1, Trim(PFormat(TblCons1500("VlCredDCompEfd"), "9999999999#,##")); "|";                                                       '15-VALOR CREDITO UTILIZADO DECLAR.COMPENSAÇÃO
                    Print #1, Trim(PFormat(TblCons1500("VlCredTrans"), "9999999999#,##")); "|";                                                          '16-VALOR CREDITO TRANSF.CISÃO
                    Print #1, Trim(PFormat(TblCons1500("VlCredOut"), "9999999999#,##")); "|";                                                            '17-VALOR CREDITO OUTRAS
                    Print #1, Trim(PFormat(TblCons1500("SldCredFim"), "9999999999#,##")); "|"                                                            '18-SALDO CREDITO A UTILIZAR OP.FUTURA
                End If
            End If
            TblCons1500.MoveNext
            If Apuracao = False Then
                R1 = R1 + 1
                R1500 = R1500 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblCons1500 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1900()
    Exit Sub 'NÃO DEVE GERAR, POIS É APENAS PARA REGIME DE CONSOLIDADO(2) E DEVE TER O F550
    '****************************************************************************************************************************
    '********************************************* REGISTRO 1900 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 1900 "
    LblMns.Caption = "1900-Tributação Lucro Presumido": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSpedPisCofins1900" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    '****************************************************************************************************************************
    Set TblCons1900 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1900.EOF) Then
        TblCons1900.MoveFirst
        While Not (TblCons1900.EOF)
            If Apuracao = False Then
                Print #1, "|";
                Print #1, "1900"; "|";                                                                                                '01-TIPO
                Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                   '02-CNPJCPF
                Print #1, Vinculo_ModeloFiscal(TblCons1900("Modelo")); "|";                                                           '03-COD.MODELO
                Print #1, MNull(TblCons1900("Serie")); "|";                                                                           '04-SERIE
                Print #1, MNull(TblCons1900("SubSerie")); "|";                                                                        '05-SUBSERIE
                Print #1, MNull(TblCons1900("TipoDoc")); "|";                                                                         '06-CODSIT
                Print #1, Trim(PFormat(TblCons1900("ValorReceita"), "9999999999#,##")); "|";                                          '07-VALORRECEITA
                Print #1, Trim(PFormat(TblCons1900("QtdDocumentos"), "9999999999#")); "|";                                            '08-QTDDOCUMENTOS
                Print #1, MNull(TblCons1900("Cst")); "|";                                                                             '09-CSTPIS
                Print #1, MNull(TblCons1900("Cst")); "|";                                                                             '10-CSTCOFINS
                Print #1, MNull(TblCons1900("Cfop")); "|";                                                                            '11-CFOP
                Print #1, "|";                                                                                                        '12-INF_COMPLEMENTAR
                Print #1, "|"                                                                                                         '13-CONTA CONTABIL
            End If
'            If Apuracao = True Then
'                ApEmpresa = EmpresaBase
'                ApData = TblCons1900("Data")
'                ApCfop  = TblCons1900("Cfop")
'                ApCstPis = TblCons1900("CstPis")
'                ApAliqPis = TblCons1900("AliqPis")
'                ApBasePis = TblCons1900("VlBcPis")
'                ApPis = TblCons1900("VlPis")
'                ApCstCofins = TblCons1900("CstCofins")
'                ApAliqCofins = TblCons1900("AliqCofins")
'                ApBaseCofins = TblCons1900("VlBcCofins")
'                ApCofins = TblCons1900("VlCofins")
'                ApBaseCred = ""
'                ApRegFiscal = "0000000000"
'                ApNatRec = ""
'                ApOrigem = "1900"
'                ApValorTrib = TblCons1900("VlBcPis")
'                ApValorNaoTrib = 0
'                ApCodCont = ""
'                ApTotal = TblCons1900("VlBcPis")
'                ApSistema = "00000000"
'                ApProduto = "000000"
'                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'                Call RegApuracao(ApEmpresa, ApData, ApCstPis, ApAliqPis, ApBasePis, ApPis, ApCstCofins, ApAliqCofins, ApBaseCofins, ApCofins, ApBaseCred, ApRegFiscal, ApNatRec, ApOrigem, ApValorTrib, ApValorNaoTrib, ApCodCont, ApTotal, ApSistema, ApProduto, ApCfop)
'                '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'            End If
            TblCons1900.MoveNext
            If Apuracao = False Then
                R1 = R1 + 1
                R1900 = R1900 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
        Wend
    End If
    Set TblCons1900 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 1990 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "1990"; "|";                                                                                                       'TIPO
    Print #1, CStr(R1); "|"                                                                                                      'TOTAL
    '****************************************************************************************************************************
    R1990 = R1990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_9001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9001 ****************************************************************
    '****************************************************************************************************************************
    If Apuracao = True Then Exit Sub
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
    If Apuracao = True Then Exit Sub
    '****************************************************************************************************************************
    If R0000 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0000"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0000, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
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
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0110 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0110"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0110, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0111 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0111"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0111, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0120 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0120"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0120, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0140 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0140"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0140, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0150"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0190 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0190"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0190, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0200"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0205 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0205"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0205, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0400 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0400"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0400, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0450 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0450"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0450, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R0600 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0600"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0600, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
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
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RA001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "A001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RA001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RA010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "A010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RA010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RA100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "A100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RA100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RA170 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "A170"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RA170, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RA990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "A990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RA990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC110 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C110"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC110, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC111 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C111"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC111, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC120 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C120"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC120, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC170 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C170"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC170, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC175 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C175"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC175, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC180 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C180"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC180, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC181 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C181"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC181, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC185 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C185"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC185, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC190 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C190"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC190, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC191 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C191"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC191, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC195 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C195"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC195, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC400 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C400"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC400, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC405 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C405"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC405, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC481 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C481"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC481, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC485 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C485"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC485, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC489 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C489"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC489, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC490 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C490"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC490, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC491 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C491"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC491, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC495 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C495"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC495, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RC501 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C501"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC501, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RC505 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C505"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC505, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RC860 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C860"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC860, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC870 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C870"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC870, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC890 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C890"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC890, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RC990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RD001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RD010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RD100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RD101 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D101"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD101, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RD105 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D105"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD105, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RD200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D200"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RD201 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D201"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD201, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RD205 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D205"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD205, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    
   '****************************************************************************************************************************
    If RD500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RD501 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D501"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD501, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RD505 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D505"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD505, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RD990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "D990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RD990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RF010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RF100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF120 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F120"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF120, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF130 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F130"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF130, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F150"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF550 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F550"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF550, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF600 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F600"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF600, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF700 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F700"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF700, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF800 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F800"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF800, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RF990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "F990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RF990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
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
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM105 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M105"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM105, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM110 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M110"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM110, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM115 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M115"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM115, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M200"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM205 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M205"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM205, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM210 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M210"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM210, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM215 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M215"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM215, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM220 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M220"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM220, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM225 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M225"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM225, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM400 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M400"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM400, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM410 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M410"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM410, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM505 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M505"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM505, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM510 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M510"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM510, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM515 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M515"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM515, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM600 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M600"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM600, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM605 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M605"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM605, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM610 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M610"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM610, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM615 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M615"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM615, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM620 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M620"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM620, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM625 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M625"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM625, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM800 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M800"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM800, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If RM810 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M810"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RM810, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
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
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R1001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R1010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R1050 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1050"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1050, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R1100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1100"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If R1500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1500"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If R1900 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1900"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1900, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If R1990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "1990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R1990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
   '****************************************************************************************************************************
    If R9001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "9001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R9001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    R9900 = R9900 + 1                                                                                                            '<<< REFERENTE AO REGISTRO 9900
    R9900 = R9900 + 1                                                                                                            '<<< REFERENTE AO REGISTRO 9999
    If R9900 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "9900"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R9900, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    R9990 = R9990 + 1                                                                                                            '<<< REFERENTE AO REGISTRO 9990
    If R9990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "9990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R9990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    R9999 = R9999 + 1                                                                                                            '<<< REFERENTE AO REGISTRO 9999
    If R9990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "9999"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(1, "99999999999999")); "|"                                                                        'TOTAL
        '************************************************************************************************************************
        R9 = R9 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    '********************************************* REGISTRO 9990 ****************************************************************
    '****************************************************************************************************************************
    R9 = R9 + 1                                                                                                                  '<<< REFERENTE AO REGISTRO 9990
    R9 = R9 + 1                                                                                                                  '<<< REFERENTE AO REGISTRO 9999
    Print #1, "|";
    Print #1, "9990"; "|";                                                                                                       'TIPO
    Print #1, CStr(R9); "|"                                                                                                      'TOTAL
    '****************************************************************************************************************************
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
    If Int(Timer - Linha_Timer) <= 1 Then Exit Sub
    Linha_Timer = Timer
    LblLinha = "L:" + CStr(Linha): DoEvents
    If Linha = LinhaAnalise Then MsgBox "Linha:" + CStr(Linha), vbExclamation, "Atenção !!!"
End Sub
Private Sub RegApuracao( _
            ByVal Empresa As String, _
            ByVal Data As Date, _
            ByVal CstPis As String, _
            ByVal AliqPis As Single, _
            ByVal BasePis As Double, _
            ByVal Pis As Double, _
            ByVal CstCofins As String, _
            ByVal AliqCofins As Single, _
            ByVal BaseCofins As Double, _
            ByVal Cofins As Double, _
            ByVal BaseCred As String, _
            ByVal RegFiscal As String, _
            ByVal NatRec As String, _
            ByVal Origem As String, _
            ByVal ValorTrib As Double, _
            ByVal ValorNaoTrib As Double, _
            ByVal CodCont As String, _
            ByVal Total As Double, _
            ByVal Sistema As String, _
            ByVal Produto As String, _
            ByVal Cfop As String)
        '**********************************************************
        LinhaApu = LinhaApu + 1
        '**********************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " SELECT    Seq_RegApuracao.NEXTVAL AS Reg FROM DUAL"
        End If
        If UsuarioBanco = "PG" Then
            SQL = " SELECT NEXTVAL(" + MSqlStr("Seq_RegApuracao") + ") AS Reg"
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        RegSeq = EmpConsolidado + PFormat(TblCons("Reg"), "############")
        Set TblCons = Nothing
        '**********************************************************
        If ChkSqldr.Value = Checked Then
            SqlLdrTxt = MSqlStr(RegSeq) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(EmpConsolidado) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(Data) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(CstPis) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(AliqPis) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(BasePis) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(Pis) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(CstCofins) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(AliqCofins) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(BaseCofins) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(Cofins) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(BaseCred) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(RegFiscal) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(NatRec) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(Origem) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(ValorTrib) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(ValorNaoTrib) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(CodCont) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlNum(Total) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(Sistema) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(Produto) + ";"
            SqlLdrTxt = SqlLdrTxt + MSqlStr(Cfop) + ";"
            SqlLdrTxt = Replace(SqlLdrTxt, "'", "")
            Print #1, SqlLdrTxt
        Else
            SQL = " INSERT /*+ APPEND*/  INTO " + TabLivSpedPisCofinsApur + " (" + Chr(13)
            SQL = SQL + "  Registro," + Chr(13)
            SQL = SQL + "  Empresa," + Chr(13)
            SQL = SQL + "  Data," + Chr(13)
            SQL = SQL + "  CstPis," + Chr(13)
            SQL = SQL + "  AliqPis," + Chr(13)
            SQL = SQL + "  BasePis," + Chr(13)
            SQL = SQL + "  Pis," + Chr(13)
            SQL = SQL + "  CstCofins," + Chr(13)
            SQL = SQL + "  AliqCofins," + Chr(13)
            SQL = SQL + "  BaseCofins," + Chr(13)
            SQL = SQL + "  Cofins," + Chr(13)
            SQL = SQL + "  BaseCred," + Chr(13)
            SQL = SQL + "  RegFiscal," + Chr(13)
            SQL = SQL + "  NatRec," + Chr(13)
            SQL = SQL + "  Origem," + Chr(13)
            SQL = SQL + "  ValorTrib," + Chr(13)
            SQL = SQL + "  ValorNaoTrib," + Chr(13)
            SQL = SQL + "  CodCont," + Chr(13)
            SQL = SQL + "  Total," + Chr(13)
            SQL = SQL + "  Sistema," + Chr(13)
            SQL = SQL + "  Produto," + Chr(13)
            SQL = SQL + "  Cfop)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(RegSeq) + "," + Chr(13)
            SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
            SQL = SQL + MSqlDat(Data) + "," + Chr(13)
            SQL = SQL + MSqlStr(CstPis) + "," + Chr(13)
            SQL = SQL + MSqlNum(AliqPis) + "," + Chr(13)
            SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)
            SQL = SQL + MSqlNum(Pis) + "," + Chr(13)
            SQL = SQL + MSqlStr(CstCofins) + "," + Chr(13)
            SQL = SQL + MSqlNum(AliqCofins) + "," + Chr(13)
            SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)
            SQL = SQL + MSqlNum(Cofins) + "," + Chr(13)
            If MNull(BaseCred) = "" Then
                SQL = SQL + "NULL" + "," + Chr(13)
            Else
                SQL = SQL + MSqlStr(BaseCred) + "," + Chr(13)
            End If
            SQL = SQL + MSqlStr(RegFiscal) + "," + Chr(13)
            SQL = SQL + MSqlStr(NatRec) + "," + Chr(13)
            SQL = SQL + MSqlStr(Origem) + "," + Chr(13)
            SQL = SQL + MSqlNum(ValorTrib) + "," + Chr(13)
            SQL = SQL + MSqlNum(ValorNaoTrib) + "," + Chr(13)
            SQL = SQL + MSqlStr(CodCont) + "," + Chr(13)
            SQL = SQL + MSqlNum(Total) + "," + Chr(13)
            SQL = SQL + MSqlStr(Sistema) + "," + Chr(13)
            SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
            SQL = SQL + MSqlStr(Cfop) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            LblSqlLdrReg = " Registro Apuração : " + RegSeq: DoEvents
        End If
        '**********************************************************
        If UsuarioBanco = "ORACLE" And ChkSqldr.Value = Unchecked Then
           If Timer - TempoCommit > Val(TxtCommit) * 60 Then
                TempoCommit = Timer
                Arquivo.CommitTrans
                Arquivo.BeginTrans
                SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER TABLE " + UCase(TabLivSpedPisCofinsApur) + " NOLOGGING'; END;"
                AbreTabela.SqlSELECT (SQL)
                SQL = " SELECT    INDEX_NAME FROM USER_IND_COLUMNS" + Chr(13)
                SQL = SQL + " WHERE TABLE_NAME ='" + UCase(TabLivSpedPisCofinsApur) + "'"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   TblCons.MoveFirst
                   While Not (TblCons.EOF)
                        SQL = " BEGIN EXECUTE IMMEDIATE 'ALTER INDEX " + TblCons("INDEX_NAME") + " NOLOGGING'; END;"
                        AbreTabela.SqlSELECT (SQL)
                        TblCons.MoveNext
                   Wend
                End If
                Set TblCons = Nothing
           End If
        End If
        '**********************************************************
        If Int(Timer - Linha_Timer) <= 1 Then Exit Sub
        Linha_Timer = Timer
        LblLinha = "L:" + CStr(LinhaApu): DoEvents
        If LinhaApu = LinhaAnalise Then MsgBox "Linha:" + CStr(Linha), vbExclamation, "Atenção !!!"
End Sub
Private Sub CmdTeste_Click()
   FrmLivAuditorSpedPisCofins.Show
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


