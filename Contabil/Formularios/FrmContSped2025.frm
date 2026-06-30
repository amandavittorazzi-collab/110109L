VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContSped2025 
   Caption         =   "Gerador do Sped Contábil-2025"
   ClientHeight    =   6405
   ClientLeft      =   60
   ClientTop       =   240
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
   Icon            =   "FrmContSped2025.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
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
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4600
         Left            =   3900
         TabIndex        =   41
         Top             =   1100
         Width           =   7545
         _ExtentX        =   13309
         _ExtentY        =   8123
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Dados do Contabilista/Diretor  "
         TabPicture(0)   =   "FrmContSped2025.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Sócios"
         TabPicture(1)   =   "FrmContSped2025.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraSocios"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame FraSocios 
            Caption         =   "Sócios"
            Height          =   1395
            Left            =   -74790
            TabIndex        =   115
            Top             =   660
            Width           =   7155
            Begin VB.CommandButton CmdSocioAdd 
               Caption         =   "+"
               BeginProperty Font 
                  Name            =   "Arial Black"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   900
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   6810
               TabIndex        =   119
               Top             =   990
               Width           =   285
            End
            Begin VB.TextBox TxtSocioCnpj 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5010
               MaxLength       =   14
               TabIndex        =   118
               ToolTipText     =   "Cnpj"
               Top             =   990
               Width           =   1680
            End
            Begin VB.TextBox TxtSocio 
               Height          =   315
               Left            =   90
               MaxLength       =   50
               TabIndex        =   117
               Top             =   990
               Width           =   4860
            End
            Begin VB.ListBox ListaSocio 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   720
               Left            =   90
               Sorted          =   -1  'True
               TabIndex        =   116
               ToolTipText     =   "Duplo Click [Excluir]"
               Top             =   210
               Width           =   6945
            End
         End
         Begin VB.Frame Frame8 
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
            Height          =   4155
            Left            =   -74940
            TabIndex        =   82
            Top             =   330
            Width           =   7455
            Begin VB.TextBox TxtEmailContabilistaII 
               Height          =   315
               Left            =   1350
               MaxLength       =   60
               TabIndex        =   96
               Top             =   3050
               Width           =   5985
            End
            Begin VB.TextBox TxtFoneContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   12
               TabIndex        =   88
               Top             =   950
               Width           =   1450
            End
            Begin VB.TextBox TxtCrcContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   90
               Top             =   1300
               Width           =   1450
            End
            Begin VB.TextBox TxtCnpjCpfContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   86
               Top             =   600
               Width           =   1680
            End
            Begin VB.TextBox TxtContabilistaII 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   84
               Top             =   250
               Width           =   6000
            End
            Begin VB.TextBox TxtQualificacaoContabilistaII 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   98
               Top             =   3400
               Width           =   3150
            End
            Begin VB.TextBox TxtQualificacaoCodContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6540
               MaxLength       =   3
               TabIndex        =   100
               Top             =   3400
               Width           =   780
            End
            Begin VB.TextBox TxtCrcUfContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3660
               MaxLength       =   2
               TabIndex        =   92
               Top             =   1300
               Width           =   405
            End
            Begin VB.TextBox TxtCrcValidadeContabilistaII 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6300
               MaxLength       =   10
               TabIndex        =   94
               Top             =   1300
               Width           =   1035
            End
            Begin VB.Label LblEmailContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Email Contador:"
               Height          =   210
               Left            =   150
               TabIndex        =   95
               Top             =   3050
               Width           =   1110
            End
            Begin VB.Label LblFoneContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Fone :"
               Height          =   210
               Left            =   150
               TabIndex        =   87
               Top             =   950
               Width           =   450
            End
            Begin VB.Label LblCrcContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Crc :"
               Height          =   210
               Left            =   150
               TabIndex        =   89
               Top             =   1300
               Width           =   345
            End
            Begin VB.Label LblCnpjCpfContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Cpf :"
               Height          =   210
               Left            =   150
               TabIndex        =   85
               Top             =   600
               Width           =   345
            End
            Begin VB.Label LblContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Contabilista :"
               Height          =   210
               Left            =   150
               TabIndex        =   83
               Top             =   250
               Width           =   915
            End
            Begin VB.Label LblQualificacaoDiretorContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Qualif.Contador:"
               Height          =   210
               Left            =   150
               TabIndex        =   97
               Top             =   3400
               Width           =   1170
            End
            Begin VB.Label LblQualificacaoCodContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Cod.Qualificação :"
               Height          =   210
               Left            =   4905
               TabIndex        =   99
               Top             =   3400
               Width           =   1500
            End
            Begin VB.Label LblCrcUfContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Crc-UF:"
               Height          =   210
               Left            =   3000
               TabIndex        =   91
               Top             =   1300
               Width           =   555
            End
            Begin VB.Label LblCrcValidadeContabilistaII 
               AutoSize        =   -1  'True
               Caption         =   "&Crc-Validade:"
               Height          =   210
               Left            =   4700
               TabIndex        =   93
               Top             =   1300
               Width           =   990
            End
         End
         Begin VB.Frame Frame1 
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
            Height          =   4155
            Left            =   60
            TabIndex        =   42
            Top             =   330
            Width           =   7455
            Begin VB.TextBox TxtEmail 
               Height          =   315
               Left            =   1350
               MaxLength       =   60
               TabIndex        =   73
               Top             =   3050
               Width           =   5985
            End
            Begin VB.TextBox TxtFax 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5880
               MaxLength       =   12
               TabIndex        =   52
               Top             =   950
               Width           =   1450
            End
            Begin VB.TextBox TxtFone 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   12
               TabIndex        =   50
               Top             =   950
               Width           =   1450
            End
            Begin VB.TextBox TxtBairro 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   66
               Top             =   2350
               Width           =   3120
            End
            Begin VB.TextBox TxtNomeDiretor 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   69
               Top             =   2700
               Width           =   3780
            End
            Begin VB.TextBox TxtNumero 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6420
               MaxLength       =   5
               TabIndex        =   64
               Top             =   2000
               Width           =   880
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   63
               Top             =   2000
               Width           =   5070
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   8
               TabIndex        =   60
               Top             =   1650
               Width           =   1000
            End
            Begin VB.TextBox TxtCrc 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   54
               Top             =   1300
               Width           =   1450
            End
            Begin VB.TextBox TxtIeRg 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5880
               MaxLength       =   11
               TabIndex        =   48
               Top             =   600
               Width           =   1450
            End
            Begin VB.TextBox TxtCnpjCpf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   11
               TabIndex        =   46
               Top             =   600
               Width           =   1680
            End
            Begin VB.TextBox TxtContabilista 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   44
               Top             =   250
               Width           =   6000
            End
            Begin VB.TextBox TxtQualificacao 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   75
               Top             =   3400
               Width           =   3150
            End
            Begin VB.TextBox TxtQualificacaoCod 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6540
               MaxLength       =   3
               TabIndex        =   77
               Top             =   3400
               Width           =   780
            End
            Begin VB.TextBox TxtCpfDiretor 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5670
               MaxLength       =   11
               TabIndex        =   71
               Top             =   2700
               Width           =   1680
            End
            Begin VB.TextBox TxtComplemento 
               Height          =   315
               Left            =   4450
               TabIndex        =   67
               Top             =   2350
               Width           =   2880
            End
            Begin VB.TextBox TxtQualificacaoCodDiretor 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6540
               MaxLength       =   3
               TabIndex        =   81
               Top             =   3750
               Width           =   780
            End
            Begin VB.TextBox TxtQualificacaoDiretor 
               Height          =   315
               Left            =   1350
               MaxLength       =   50
               TabIndex        =   79
               Top             =   3750
               Width           =   3150
            End
            Begin VB.TextBox TxtCrcUf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3660
               MaxLength       =   2
               TabIndex        =   56
               Top             =   1300
               Width           =   405
            End
            Begin VB.TextBox TxtCrcValidade 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6300
               MaxLength       =   10
               TabIndex        =   58
               Top             =   1300
               Width           =   1035
            End
            Begin VB.Label LblEmail 
               AutoSize        =   -1  'True
               Caption         =   "&Email Contador:"
               Height          =   210
               Left            =   150
               TabIndex        =   72
               Top             =   3050
               Width           =   1110
            End
            Begin VB.Label LblFax 
               AutoSize        =   -1  'True
               Caption         =   "&Fax :"
               Height          =   210
               Left            =   4700
               TabIndex        =   51
               Top             =   950
               Width           =   360
            End
            Begin VB.Label LblFone 
               AutoSize        =   -1  'True
               Caption         =   "&Fone :"
               Height          =   210
               Left            =   150
               TabIndex        =   49
               Top             =   950
               Width           =   450
            End
            Begin VB.Label LblBairro 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Left            =   150
               TabIndex        =   65
               Top             =   2350
               Width           =   525
            End
            Begin VB.Label LblDiretor 
               AutoSize        =   -1  'True
               Caption         =   "&Diretor :"
               Height          =   210
               Left            =   150
               TabIndex        =   68
               Top             =   2700
               Width           =   570
            End
            Begin VB.Label LblEndereco 
               AutoSize        =   -1  'True
               Caption         =   "&Endereço :"
               Height          =   210
               Left            =   150
               TabIndex        =   62
               Top             =   2000
               Width           =   780
            End
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2355
               TabIndex        =   61
               Top             =   1650
               Width           =   4965
            End
            Begin VB.Label LblCep 
               AutoSize        =   -1  'True
               Caption         =   "&Cep :"
               Height          =   210
               Left            =   150
               TabIndex        =   59
               Top             =   1650
               Width           =   375
            End
            Begin VB.Label LblCrc 
               AutoSize        =   -1  'True
               Caption         =   "&Crc :"
               Height          =   210
               Left            =   150
               TabIndex        =   53
               Top             =   1300
               Width           =   345
            End
            Begin VB.Label LblIeRg 
               AutoSize        =   -1  'True
               Caption         =   "&Inscr.Est./Rg :"
               Height          =   210
               Left            =   4700
               TabIndex        =   47
               Top             =   600
               Width           =   1005
            End
            Begin VB.Label LblCnpjCpf 
               AutoSize        =   -1  'True
               Caption         =   "&Cpf :"
               Height          =   210
               Left            =   150
               TabIndex        =   45
               Top             =   600
               Width           =   345
            End
            Begin VB.Label LblContabilista 
               AutoSize        =   -1  'True
               Caption         =   "&Contabilista :"
               Height          =   210
               Left            =   150
               TabIndex        =   43
               Top             =   250
               Width           =   915
            End
            Begin VB.Label LblQualificacao 
               AutoSize        =   -1  'True
               Caption         =   "&Qualif.Contador:"
               Height          =   210
               Left            =   150
               TabIndex        =   74
               Top             =   3400
               Width           =   1170
            End
            Begin VB.Label LblQualificacaoCod 
               AutoSize        =   -1  'True
               Caption         =   "&Cod.Qualificação :"
               Height          =   210
               Left            =   4905
               TabIndex        =   76
               Top             =   3400
               Width           =   1500
            End
            Begin VB.Label LblCpfDiretor 
               AutoSize        =   -1  'True
               Caption         =   "&Cpf :"
               Height          =   210
               Left            =   5250
               TabIndex        =   70
               Top             =   2700
               Width           =   345
            End
            Begin VB.Label LblQualificacaoCodDiretor 
               AutoSize        =   -1  'True
               Caption         =   "&Cod.Qualificação :"
               Height          =   210
               Left            =   4905
               TabIndex        =   80
               Top             =   3750
               Width           =   1500
            End
            Begin VB.Label LblQualificacaoDiretor 
               AutoSize        =   -1  'True
               Caption         =   "&Qualifi Diretor :"
               Height          =   210
               Left            =   150
               TabIndex        =   78
               Top             =   3750
               Width           =   1065
            End
            Begin VB.Label LblCrcUf 
               AutoSize        =   -1  'True
               Caption         =   "&Crc-UF:"
               Height          =   210
               Left            =   3000
               TabIndex        =   55
               Top             =   1300
               Width           =   555
            End
            Begin VB.Label LblCrcValidade 
               AutoSize        =   -1  'True
               Caption         =   "&Crc-Validade:"
               Height          =   210
               Left            =   4700
               TabIndex        =   57
               Top             =   1300
               Width           =   990
            End
         End
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   765
         Left            =   45
         TabIndex        =   32
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5490
         Width           =   1875
         _Version        =   65536
         _ExtentX        =   3307
         _ExtentY        =   1349
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmContSped2025.frx":0902
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   135
         Left            =   3930
         Top             =   6120
         Visible         =   0   'False
         Width           =   7485
         _ExtentX        =   13203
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
         Picture         =   "FrmContSped2025.frx":0C1C
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.Frame Frame2 
         Height          =   5190
         Left            =   30
         TabIndex        =   1
         Top             =   180
         Width           =   3850
         Begin VB.CheckBox ChkI157 
            Caption         =   "I157-Mudança Pl.Contas"
            ForeColor       =   &H00C000C0&
            Height          =   210
            Left            =   150
            TabIndex        =   113
            ToolTipText     =   "Houve Mudança no Plano de Contas"
            Top             =   2280
            Width           =   2100
         End
         Begin VB.CheckBox ChkJAnual 
            Caption         =   "Bloco J Anual"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   2310
            TabIndex        =   114
            ToolTipText     =   "Descarregar Bloco J Anual - Obrigatório ter uma Dmpl ou Dlpa Anual"
            Top             =   2300
            Width           =   1500
         End
         Begin VB.Frame FraJ800 
            Caption         =   "J800"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   465
            Left            =   90
            TabIndex        =   107
            Top             =   990
            Width           =   3700
            Begin VB.CommandButton CmdJ800 
               Caption         =   "Anual"
               Height          =   210
               Index           =   0
               Left            =   90
               TabIndex        =   108
               Top             =   200
               Width           =   675
            End
            Begin VB.CommandButton CmdJ800 
               Caption         =   "4o.Trim"
               Height          =   210
               Index           =   4
               Left            =   2970
               TabIndex        =   112
               Top             =   200
               Width           =   675
            End
            Begin VB.CommandButton CmdJ800 
               Caption         =   "3o.Trim"
               Height          =   210
               Index           =   3
               Left            =   2280
               TabIndex        =   111
               Top             =   200
               Width           =   675
            End
            Begin VB.CommandButton CmdJ800 
               Caption         =   "2o.Trim"
               Height          =   210
               Index           =   2
               Left            =   1590
               TabIndex        =   110
               Top             =   200
               Width           =   675
            End
            Begin VB.CommandButton CmdJ800 
               Caption         =   "1o.Trim"
               Height          =   210
               Index           =   1
               Left            =   900
               TabIndex        =   109
               Top             =   200
               Width           =   675
            End
         End
         Begin VB.Frame FraHash 
            Height          =   1635
            Left            =   3420
            TabIndex        =   104
            Top             =   4290
            Visible         =   0   'False
            Width           =   3825
            Begin VB.TextBox TxtHash 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   60
               MaxLength       =   40
               TabIndex        =   105
               Top             =   825
               Width           =   3700
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Informe o Código do Hash :"
               Height          =   210
               Left            =   60
               TabIndex        =   106
               Top             =   630
               Width           =   1950
            End
         End
         Begin VB.Frame Frame7 
            BorderStyle     =   0  'None
            Height          =   405
            Left            =   2790
            TabIndex        =   101
            Top             =   3630
            Width           =   885
            Begin VB.OptionButton OptDmplDlpa 
               Caption         =   "Dlpa"
               Height          =   210
               Index           =   1
               Left            =   90
               TabIndex        =   103
               Top             =   180
               Width           =   800
            End
            Begin VB.OptionButton OptDmplDlpa 
               Caption         =   "Dmpl"
               Height          =   210
               Index           =   0
               Left            =   90
               TabIndex        =   102
               Top             =   0
               Value           =   -1  'True
               Width           =   800
            End
         End
         Begin VB.TextBox TxtSocios 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3495
            MaxLength       =   3
            TabIndex        =   39
            ToolTipText     =   "Numero de Sócios"
            Top             =   1950
            Width           =   270
         End
         Begin VB.Frame FraReal 
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   90
            TabIndex        =   36
            Top             =   2820
            Width           =   3705
            Begin VB.OptionButton OptLucro 
               Caption         =   "Lucro Real"
               Height          =   210
               Index           =   0
               Left            =   0
               TabIndex        =   38
               Top             =   30
               Value           =   -1  'True
               Width           =   1155
            End
            Begin VB.OptionButton OptLucro 
               Caption         =   "Lucro Presumido"
               Height          =   210
               Index           =   1
               Left            =   2100
               TabIndex        =   37
               Top             =   30
               Width           =   1560
            End
         End
         Begin VB.TextBox TxtNumLiv 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1935
            TabIndex        =   22
            ToolTipText     =   "Número da Ordem do Livro Diario."
            Top             =   3680
            Width           =   720
         End
         Begin VB.Frame FraCentralizado 
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   600
            TabIndex        =   6
            Top             =   690
            Width           =   3200
            Begin VB.OptionButton OptCentralizado 
               Caption         =   "Descentralizado"
               Height          =   225
               Index           =   1
               Left            =   1500
               TabIndex        =   8
               Top             =   0
               Width           =   1500
            End
            Begin VB.OptionButton OptCentralizado 
               Caption         =   "Centralizado"
               Height          =   225
               Index           =   0
               Left            =   0
               TabIndex        =   7
               Top             =   0
               Value           =   -1  'True
               Width           =   1200
            End
         End
         Begin VB.Frame FraNormal 
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   90
            TabIndex        =   15
            Top             =   2550
            Width           =   3705
            Begin VB.OptionButton OptFinalidade 
               Caption         =   "Troca de NIRE"
               Height          =   210
               Index           =   2
               Left            =   2300
               TabIndex        =   18
               Top             =   0
               Width           =   1350
            End
            Begin VB.OptionButton OptFinalidade 
               Caption         =   "Retificadora"
               Height          =   210
               Index           =   1
               Left            =   1000
               TabIndex        =   17
               Top             =   0
               Width           =   1200
            End
            Begin VB.OptionButton OptFinalidade 
               Caption         =   "Normal"
               Height          =   210
               Index           =   0
               Left            =   0
               TabIndex        =   16
               Top             =   0
               Value           =   -1  'True
               Width           =   790
            End
         End
         Begin VB.TextBox TxtArquivo 
            Height          =   315
            Left            =   90
            TabIndex        =   20
            Top             =   3300
            Width           =   3700
         End
         Begin VB.TextBox TxtPorte 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2550
            MaxLength       =   13
            TabIndex        =   14
            Top             =   1950
            Width           =   270
         End
         Begin VB.TextBox TxtNire 
            Height          =   315
            Left            =   90
            MaxLength       =   30
            TabIndex        =   10
            Top             =   1630
            Width           =   3700
         End
         Begin VB.TextBox TxtAbertura 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1650
            MaxLength       =   13
            TabIndex        =   12
            ToolTipText     =   "0-Normal 1-Abertura 2-Resultante de cisão/fusão 3-Início de obrigatoriedade da entrega"
            Top             =   1950
            Width           =   270
         End
         Begin VB.TextBox TxtResultado 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1935
            MaxLength       =   13
            TabIndex        =   24
            ToolTipText     =   "Use a conta do Grupo 2-Passivo"
            Top             =   4050
            Width           =   1860
         End
         Begin VB.Frame FraAnualTrimestral 
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   600
            TabIndex        =   3
            Top             =   400
            Width           =   3200
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Anual"
               Height          =   225
               Index           =   0
               Left            =   0
               TabIndex        =   4
               Top             =   0
               Width           =   750
            End
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Trimestral"
               Height          =   225
               Index           =   1
               Left            =   1500
               TabIndex        =   5
               Top             =   0
               Width           =   1000
            End
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3080
            MaxLength       =   4
            TabIndex        =   28
            Top             =   4425
            Width           =   720
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1935
            MaxLength       =   4
            TabIndex        =   26
            Top             =   4425
            Width           =   720
         End
         Begin VBUProgressBarControl.VBUProgress Termometro1 
            Height          =   70
            Left            =   30
            Top             =   5040
            Visible         =   0   'False
            Width           =   3765
            _ExtentX        =   6641
            _ExtentY        =   132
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
            Picture         =   "FrmContSped2025.frx":0C38
            FillStyle       =   1
            BorderStyle     =   0
            Value           =   50
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   435
            Left            =   30
            Picture         =   "FrmContSped2025.frx":0C54
            Stretch         =   -1  'True
            Top             =   150
            Width           =   495
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Sócios:"
            Height          =   210
            Left            =   2940
            TabIndex        =   40
            Top             =   1950
            Width           =   540
         End
         Begin VB.Label Label8 
            Caption         =   "Núm.Livro:"
            Height          =   255
            Left            =   90
            TabIndex        =   21
            Top             =   3680
            Width           =   800
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Caminho do Arquivo:"
            Height          =   210
            Left            =   90
            TabIndex        =   19
            Top             =   3105
            Width           =   1545
         End
         Begin VB.Label LblPorte 
            AutoSize        =   -1  'True
            Caption         =   "&Porte :"
            Height          =   210
            Left            =   1995
            TabIndex        =   13
            Top             =   1950
            Width           =   465
         End
         Begin VB.Label LblNire 
            AutoSize        =   -1  'True
            Caption         =   "&Junta Comercial/NIRE:"
            Height          =   210
            Left            =   90
            TabIndex        =   9
            Top             =   1430
            Width           =   1560
         End
         Begin VB.Label LblAbertura 
            AutoSize        =   -1  'True
            Caption         =   "&Indicador Abertura :"
            Height          =   210
            Left            =   90
            TabIndex        =   11
            Top             =   1950
            Width           =   1440
         End
         Begin VB.Label LblResultado 
            AutoSize        =   -1  'True
            Caption         =   "&Conta de Resultado :"
            Height          =   210
            Left            =   90
            TabIndex        =   23
            Top             =   4050
            Width           =   1500
         End
         Begin VB.Label LblLayOut 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Lay-out : 2024/2025"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   240
            Left            =   1170
            TabIndex        =   2
            Top             =   150
            Width           =   1815
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   30
            TabIndex        =   34
            Top             =   4770
            Width           =   3765
         End
         Begin VB.Label LblA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2775
            TabIndex        =   27
            Top             =   4440
            Width           =   120
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo (MMAA) :"
            Height          =   210
            Left            =   90
            TabIndex        =   25
            Top             =   4470
            Width           =   1275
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
         Height          =   750
         Left            =   1920
         TabIndex        =   33
         ToolTipText     =   "Sair"
         Top             =   5490
         Width           =   1875
         _Version        =   65536
         _ExtentX        =   3307
         _ExtentY        =   1323
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContSped2025.frx":DE22
      End
      Begin VBUProgressBarControl.VBUProgress XTermometro 
         Height          =   345
         Left            =   3930
         Top             =   5730
         Visible         =   0   'False
         Width           =   6435
         _ExtentX        =   11351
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
         Picture         =   "FrmContSped2025.frx":E13C
         FillStyle       =   1
         Value           =   50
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
         Left            =   10410
         TabIndex        =   35
         Top             =   5730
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
         TabIndex        =   30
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
         TabIndex        =   29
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
         TabIndex        =   31
         Top             =   630
         Width           =   3900
      End
   End
End
Attribute VB_Name = "FrmContSped2025"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
'********************************************************************************************************************************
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
Dim DataTrimInicio As Date
Dim DataTrimTermino As Date
'********************************************************************************************************************************
Dim DmplDlpa As String
'********************************************************************************************************************************
Dim SaldoJ215 As Double
'********************************************************************************************************************************
Dim MotRetif As String
'********************************************************************************************************************************
Dim RegTeste As Single
'********************************************************************************************************************************
Dim E0
Dim H0
Dim R0
Dim R0000
Dim R0001
Dim R0007
Dim R0020
Dim R0035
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
Dim RI157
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
Dim RJ200
Dim RJ210
Dim RJ215
Dim RJ800
Dim RJ801
Dim RJ900
Dim RJ930
Dim RJ932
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
Private ToolTip As cTooltip

'********************************************************************************************************************************
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    XTermometro.Visible = False
    '****************************************************************************************************************************
    FraHash.Left = 0
    FraHash.Top = 3100
    FraHash.Visible = False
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
    TxtArquivo = UCase("F:\SPED\CONTABIL\CONT" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    ToolMensagem
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    StartWait = False
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    LblEmpresa = TblWorkEmp("Empresa") + "-" + TblConsEmpresa("Nome") + vbCrLf + "CNPJ:" + TblConsEmpresa("Cnpj")
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    TxtDataInicio = "01" + Format(TblWorkEmp("Data"), "YY")
    TxtDataTermino = Format(TblWorkEmp("Data"), "MMYY")
    DataInicio = MDataPri(TxtDataInicio)
    DataTermino = MDataUlt(TxtDataTermino)
    '****************************************************************************************************************************
    LblPeriodo.Caption = TxtDataInicio + " A " + TxtDataTermino
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE ContContador SET " + Chr(13)
    SQL = SQL + " Nire = " + MSqlStr(TblConsLivEmpresa("JuntaComercial")) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    Set TblConsLivEmpresa = Nothing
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
        If Not (IsNull(TblContContador("CrcUf"))) Then TxtCrcUf = Trim(TblContContador("CrcUf")) Else TxtCrcUf = ""
        If Not (IsNull(TblContContador("CrcValidade"))) Then TxtCrcValidade = Trim(TblContContador("CrcValidade")) Else TxtCrcValidade = ""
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
        If Not (IsNull(TblContContador("QualificacaoDiretor"))) Then TxtQualificacaoDiretor = Trim(TblContContador("QualificacaoDiretor")) Else TxtQualificacaoDiretor = ""
        If Not (IsNull(TblContContador("QualificacaoCodDiretor"))) Then TxtQualificacaoCodDiretor = Trim(TblContContador("QualificacaoCodDiretor")) Else TxtQualificacaoCodDiretor = ""
        If Not (IsNull(TblContContador("Nire"))) Then TxtNire = Trim(TblContContador("Nire")) Else TxtNire = ""
        If Not (IsNull(TblContContador("Abertura"))) Then TxtAbertura = Trim(TblContContador("Abertura")) Else TxtAbertura = ""
        If Not (IsNull(TblContContador("Porte"))) Then TxtPorte = Trim(TblContContador("Porte")) Else TxtPorte = ""
        If Not (IsNull(TblContContador("Socios"))) Then TxtSocios = Trim(TblContContador("Socios")) Else TxtSocios = ""
        If Not (IsNull(TblContContador("Resultado"))) Then TxtResultado = Trim(TblContContador("Resultado")) Else TxtResultado = ""
        If Not (IsNull(TblContContador("ContabilistaII"))) Then TxtContabilistaII = Trim(TblContContador("ContabilistaII")) Else TxtContabilistaII = ""
        If Not (IsNull(TblContContador("CnpjCpfContabilistaII"))) Then TxtCnpjCpfContabilistaII = Trim(TblContContador("CnpjCpfContabilistaII")) Else TxtCnpjCpfContabilistaII = ""
        If Not (IsNull(TblContContador("FoneContabilistaII"))) Then TxtFoneContabilistaII = Trim(TblContContador("FoneContabilistaII")) Else TxtFoneContabilistaII = ""
        If Not (IsNull(TblContContador("CrcContabilistaII"))) Then TxtCrcContabilistaII = Trim(TblContContador("CrcContabilistaII")) Else TxtCrcContabilistaII = ""
        If Not (IsNull(TblContContador("CrcUfContabilistaII"))) Then TxtCrcUfContabilistaII = Trim(TblContContador("CrcUfContabilistaII")) Else TxtCrcUfContabilistaII = ""
        If Not (IsNull(TblContContador("CrcValidadeContabilistaII"))) Then TxtCrcValidadeContabilistaII = Trim(TblContContador("CrcValidadeContabilistaII")) Else TxtCrcValidadeContabilistaII = ""
        If Not (IsNull(TblContContador("EmailContabilistaII"))) Then TxtEmailContabilistaII = Trim(TblContContador("EmailContabilistaII")) Else TxtEmailContabilistaII = ""
        If Not (IsNull(TblContContador("QualificacaoContabilistaII"))) Then TxtQualificacaoContabilistaII = Trim(TblContContador("QualificacaoContabilistaII")) Else TxtQualificacaoContabilistaII = ""
        If Not (IsNull(TblContContador("QualificacaoCodContabilistaII"))) Then TxtQualificacaoCodContabilistaII = Trim(TblContContador("QualificacaoCodContabilistaII")) Else TxtQualificacaoCodContabilistaII = ""
        OptLucro(MVal(TblContContador("Lucro"))).Value = True
    End If
    '****************************************************************************************************************************
    DispSocios
    '****************************************************************************************************************************
    DmplDlpa = "Dmpl"
    '****************************************************************************************************************************
    OptPeriodo(1).Value = True
    '****************************************************************************************************************************
    DescricaoCep
    TabNavegacao.Tab = 0
    CmdImpOk.SetFocus
End Sub
'********************************************************************************************************************************
Private Sub ChkJAnual_Click()
    If ChkJAnual.Value = 1 Then
        SQL = " SELECT COUNT(*) FROM ContDlpaCta" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Linha = '001'" + Chr(13)
        SQL = SQL + " AND   Coluna = '01'" + Chr(13)
        SQL = SQL + " AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
        '*** CORRECAO BUG3: nao exigir ATM=A (ContDlpaCta); a geracao anual usa o cadastro trimestral, basta existir DMPL/DLPA da empresa no ano. ***
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            Set TblCons = Nothing
            SQL = " SELECT COUNT(*) FROM ContDmplCta" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Linha = '001'" + Chr(13)
            SQL = SQL + " AND   Coluna = '01'" + Chr(13)
            SQL = SQL + " AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            '*** CORRECAO BUG3: nao exigir ATM=A (ContDmplCta); idem acima. ***
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) = 0 Then
                Set TblCons = Nothing
                MsgBox "Obrigatório ter uma" + Chr(13) + "Dlpa ou Dmpl Anual !!!", vbExclamation, "Atenção!!!"
                ChkJAnual.Value = 0
            End If
        End If
        Set TblCons = Nothing
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdJ800_Click(Index As Integer)
    Dim ArqRtf                                                                 As String
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    MkDir ("F:\Sped")
    MkDir ("F:\Sped\Contabil")
    MkDir ("F:\Sped\Contabil\J800")
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    If Index = 0 Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "12" + Format(TblWorkEmp("Data"), "YY") + "A.Rtf"): Per = "Anual"
    If Index = 1 Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "03" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "1o.Trimestre"
    If Index = 2 Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "06" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "2o.Trimestre"
    If Index = 3 Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "09" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "3o.Trimestre"
    If Index = 4 Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "12" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "4o.Trimestre"
    '****************************************************************************************************************************
    Me.Hide
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "001-Demonstração do Resultado" + Chr(13) + "Abrangente do Período ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "001")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "002-Demonstração dos Fluxos de Caixa ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "002")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "003-Demonstração do Valor Adicionado ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "003")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "010-Notas Explicativas ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "010")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "011-Relatório da Administração ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "011")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "012-Parecer dos Auditores ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "012")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Referência:" + Per + Chr(13) + Chr(13) + "099-Outros ???", vbQuestion + vbYesNo, "Atenção !!! - Geração J800")
    If Msg = vbYes Then
        ArqRtf = Replace(ArqRtfBase, "###", "099")
        GoSub AbreArq
    End If
    If ArquivExiste(ArqRtf) Then
       If FileLen(ArqRtf) < 10 Then Kill ArqRtf
    End If
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
AbreArq:
    '****************************************************************************************************************************
    If ArquivExiste("C:\Program Files\Windows Nt\Accessories\Wordpad.Exe") Then
        If Not (ArquivExiste(ArqRtf)) Then
            Open ArqRtf For Output As #100
            Close #100
        End If
        '************************************************************************************************************************
        Arq = Chr(34) + ArqRtf + Chr(34)
        ArqOpen = PastaLinner + "ArqRtf.Bat"
        Open ArqOpen For Output As #1
        Print #1, Chr(34) + "C:\Program Files\Windows Nt\Accessories\Wordpad.Exe" + Chr(34) + " " + Arq
        Close #1
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run ArqOpen, vbMinimizedFocus, 1
        Set Chamada = Nothing
        '************************************************************************************************************************
    Else
        If ArquivExiste("C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Accessories\Wordpad.Exe") Then
            If Not (ArquivExiste(ArqRtf)) Then
                Open ArqRtf For Output As #100
                Close #100
            End If
            '********************************************************************************************************************
            Arq = Chr(34) + ArqRtf + Chr(34)
            ArqOpen = PastaLinner + "ArqRtf.Bat"
            Open ArqOpen For Output As #1
            Print #1, Chr(34) + "C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Accessories\Wordpad.Exe" + Chr(34) + " " + Arq
            Close #1
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run ArqOpen, vbMinimizedFocus, 1
            Set Chamada = Nothing
            '********************************************************************************************************************
        Else
            If Not (ArquivExiste(ArqRtf)) Then
                Open ArqRtf For Output As #100
                Close #100
            End If
            Arq = Chr(34) + ArqRtf + Chr(34)
           'MsgBox "Tentando Abrir " + Chr(13) + Chr(13) + ArqRtf
            ArqOpen = PastaLinner + "ArqRtf.Bat"
            Open ArqOpen For Output As #1
            Print #1, Arq
            Close #1
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run ArqOpen, vbMinimizedFocus, 1
            Set Chamada = Nothing
        End If
    End If
    '****************************************************************************************************************************
    Return
    '****************************************************************************************************************************
End Sub
Private Sub ToolMensagem()
    '******* TOOLTIPMULTIPLAS LINHAS ************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Arial"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 400       ' In Pixels
        .VisibleTime = 15000  ' In Milliseconds, 2000 = 2 seconds
        .DelayTime = 500      ' In Milliseconds
        .AddControl TxtPorte, "       0-Pequeno Porte              1-Grande Porte" + vbCrLf + vbCrLf + "      É considerado Empresa de Grande Porte " + vbCrLf + vbCrLf + "Entidade  sujeita  a  auditoria  independente  com" + vbCrLf + "Ativo  Total  superior  a  R$ 240.000.000,00    ou " + vbCrLf + "Receita Bruta Anual superior R$ 300.000.000,00."
         Set .Font = ToolTipFont
    End With
    '********************************************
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
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcUf": CpoTxt(NCpo) = TxtCrcUf: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcValidade": CpoTxt(NCpo) = TxtCrcValidade: CpoMas(NCpo) = "##/##/####"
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
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoDiretor": CpoTxt(NCpo) = TxtQualificacaoDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCodDiretor": CpoTxt(NCpo) = TxtQualificacaoCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nire": CpoTxt(NCpo) = TxtNire: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Abertura": CpoTxt(NCpo) = TxtAbertura: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Porte": CpoTxt(NCpo) = TxtPorte: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Socios": CpoTxt(NCpo) = TxtSocios: CpoMas(NCpo) = "99#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Resultado": CpoTxt(NCpo) = TxtResultado: CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilistaII": CpoTxt(NCpo) = TxtContabilistaII: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpfContabilistaII": CpoTxt(NCpo) = TxtCnpjCpfContabilistaII: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "FoneContabilistaII": CpoTxt(NCpo) = TxtFoneContabilistaII: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcContabilistaII": CpoTxt(NCpo) = TxtCrcContabilistaII: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcUfContabilistaII": CpoTxt(NCpo) = TxtCrcUfContabilistaII: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcValidadeContabilistaII": CpoTxt(NCpo) = TxtCrcValidadeContabilistaII: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmailContabilistaII": CpoTxt(NCpo) = TxtEmailContabilistaII: CpoMas(NCpo) = "A60"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoContabilistaII": CpoTxt(NCpo) = TxtQualificacaoContabilistaII: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCodContabilistaII": CpoTxt(NCpo) = TxtQualificacaoCodContabilistaII: CpoMas(NCpo) = "A3"
    '****************************************************************************************************************************
    If OptLucro(0).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "Lucro": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "#"
    If OptLucro(1).Value = True Then NCpo = NCpo + 1: Cpo(NCpo) = "Lucro": CpoTxt(NCpo) = "1": CpoMas(NCpo) = "#"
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
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    SQL = "UPDATE LivCadEmpresa SET " + Chr(13)
    SQL = SQL + " JuntaComercial = " + MSqlStr(TxtNire) + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub OptDmplDlpa_Click(Index As Integer)
    If Index = 0 Then
       DmplDlpa = "Dmpl"
    Else
       DmplDlpa = "Dlpa"
    End If
End Sub

'********************************************************************************************************************************
Private Sub OptFinalidade_Click(Index As Integer)
    Dim Ms As String
    If Index = 1 Then
        If MotRetif = "" Then
            Ms = ""
            Ms = Ms + "CÓDIGO DO MOTIVO DA RETIFICAÇÃO:" + Chr(13)
            Ms = Ms + "001 - Mudanças de saldos das contas que não podem ser realizadas por meio de lançamentos extemporâneos" + Chr(13)
            Ms = Ms + "002 - Alteração de assinatura" + Chr(13)
            Ms = Ms + "003 - Alteração de demonstrações contábeis" + Chr(13)
            Ms = Ms + "004 - Alteração da forma de escrituração contábil" + Chr(13)
            Ms = Ms + "005 - Alteração do número do livro" + Chr(13)
            Ms = Ms + "099 - Outros" + Chr(13) + Chr(13)
1000
            MotRetif = UCase(InputBox(Ms + "INFORME O CÓDIGO (CCC)", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
            MotRetif = PFormat(MotRetif, "###")
            If MotRetif = "000" Then
               OptFinalidade(0).Value = True
               TxtHash = ""
               MotRetif = ""
               Exit Sub
            Else
               If (MotRetif >= "001" And MotRetif <= "005") Or MotRetif = "099" Then
                  GoTo 2000
               Else
                  GoTo 1000
               End If
            End If
        End If
2000
        OptFinalidade(1).Value = True
        FraHash.Visible = True
        TxtHash.SetFocus
    Else
        TxtHash = ""
        MotRetif = ""
    End If
End Sub
Private Sub OptFinalidade_GotFocus(Index As Integer)
    If Index = 1 Then
        OptFinalidade_Click (1)
    Else
        FraHash.Visible = False
        TxtHash = ""
        OptFinalidade(Index).Value = True
    End If
End Sub
Private Sub OptPeriodo_Click(Index As Integer)
    '****************************************************************************************************************************
    If StartWait = True Then Exit Sub
    '****************************************************************************************************************************
    If Index = 0 Then
       CmdJ800(0).Enabled = True
       CmdJ800(1).Enabled = False
       CmdJ800(2).Enabled = False
       CmdJ800(3).Enabled = False
       CmdJ800(4).Enabled = False
    Else
       CmdJ800(0).Enabled = False
       CmdJ800(1).Enabled = True
       CmdJ800(2).Enabled = True
       CmdJ800(3).Enabled = True
       CmdJ800(4).Enabled = True
    End If
End Sub
Private Sub TxtHash_GotFocus()
    TxtHash.SelStart = 0
    TxtHash.SelLength = Len(TxtHash)
    TxtHash.BackColor = &H80000016
End Sub
Private Sub TxtHash_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtHash_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHash_LostFocus()
    TxtHash.BackColor = &H80000005
    FraHash.Visible = False
    CmdImpOk.SetFocus
End Sub
Private Sub TxtNire_GotFocus()
    TxtNire.SelStart = 0
    TxtNire.SelLength = Len(TxtNire)
    TxtNire.BackColor = &H80000016
End Sub
Private Sub TxtNire_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNire_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNire_LostFocus()
    TxtNire.BackColor = &H80000005
End Sub
Private Sub TxtAbertura_GotFocus()
    TxtAbertura.SelStart = 0
    TxtAbertura.SelLength = Len(TxtAbertura)
    TxtAbertura.BackColor = &H80000016
End Sub
Private Sub TxtAbertura_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAbertura_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Chr(KeyAscii) < "0" Or Chr(KeyAscii) > "3" Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAbertura_LostFocus()
    TxtAbertura.BackColor = &H80000005
    GravarContador
End Sub
Private Sub TxtPorte_GotFocus()
    TxtPorte.SelStart = 0
    TxtPorte.SelLength = Len(TxtPorte)
    TxtPorte.BackColor = &H80000016
End Sub
Private Sub TxtPorte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPorte_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Chr(KeyAscii) < "0" Or Chr(KeyAscii) > "1" Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPorte_LostFocus()
    TxtPorte.BackColor = &H80000005
    GravarContador
End Sub
Private Sub TxtSocios_GotFocus()
    TxtSocios.SelStart = 0
    TxtSocios.SelLength = Len(TxtSocios)
    TxtSocios.BackColor = &H80000016
End Sub
Private Sub TxtSocios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSocios_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Chr(KeyAscii) < "0" Or Chr(KeyAscii) > "9" Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSocios_LostFocus()
    TxtSocios.BackColor = &H80000005
    GravarContador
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
Private Sub TxtNumLiv_LostFocus()
    TxtNumLiv.BackColor = &H80000005
End Sub
Private Sub TxtResultado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtResultado.SelStart = 0
    TxtResultado.SelLength = Len(TxtResultado)
    TxtResultado.BackColor = &H80000016
End Sub
Private Sub TxtResultado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtResultado = ""
        FocoPoint = True
        Set Foco = Me.TxtResultado
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtResultado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtResultado_LostFocus()
    MensStatusBar ""
    If Len(TxtResultado) <> 0 Then
        If Len(TxtResultado) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtResultado, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtResultado = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtResultado: Mascara: TxtResultado = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtResultado) < 999999 Then
           TxtResultado = Left(CStr(MVal(TxtResultado)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtResultado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção!!!"
    End If
    Set TblCons = Nothing
    TxtResultado.BackColor = &H80000005
    GravarContador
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
    GravarContador
End Sub
Private Sub TxtContabilistaII_GotFocus()
    TxtContabilistaII.SelStart = 0
    TxtContabilistaII.SelLength = Len(TxtContabilistaII)
    TxtContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilistaII_LostFocus()
    TxtContabilistaII.BackColor = &H80000005
    GravarContador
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
    GravarContador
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
    GravarContador
End Sub
Private Sub TxtCnpjCpfContabilistaII_GotFocus()
    TxtCnpjCpfContabilistaII.SelStart = 0
    TxtCnpjCpfContabilistaII.SelLength = Len(TxtCnpjCpfContabilistaII)
    TxtCnpjCpfContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpfContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpfContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpfContabilistaII_LostFocus()
    TxtCnpjCpfContabilistaII.BackColor = &H80000005
    If Len(TxtCnpjCpfContabilistaII) <> 0 Then
        TxtCnpjCpfContabilistaII = PFormat(TxtCnpjCpfContabilistaII, "{###########}")
    End If
    GravarContador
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
    GravarContador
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
    GravarContador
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
    GravarContador
End Sub
Private Sub TxtCrcContabilistaII_GotFocus()
    TxtCrcContabilistaII.SelStart = 0
    TxtCrcContabilistaII.SelLength = Len(TxtCrcContabilistaII)
    TxtCrcContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtCrcContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrcContabilistaII_LostFocus()
    TxtCrcContabilistaII.BackColor = &H80000005
    GravarContador
End Sub
Private Sub TxtCrcUf_GotFocus()
    TxtCrcUf.SelStart = 0
    TxtCrcUf.SelLength = Len(TxtCrcUf)
    TxtCrcUf.BackColor = &H80000016
End Sub
Private Sub TxtCrcUf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcUf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrcUf_LostFocus()
    TxtCrcUf.BackColor = &H80000005
    If Vinculo_UF(TxtCrcUf) = False Then
        MsgBox "UF Inválido", vbExclamation, "Atenção!!!"
        TxtCrcUf.SetFocus
    End If
    GravarContador
End Sub
Private Sub TxtCrcUfContabilistaII_GotFocus()
    TxtCrcUfContabilistaII.SelStart = 0
    TxtCrcUfContabilistaII.SelLength = Len(TxtCrcUfContabilistaII)
    TxtCrcUfContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtCrcUfContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcUfContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrcUfContabilistaII_LostFocus()
    TxtCrcUfContabilistaII.BackColor = &H80000005
    If Vinculo_UF(TxtCrcUfContabilistaII) = False Then
        MsgBox "UF Inválido", vbExclamation, "Atenção!!!"
        TxtCrcUfContabilistaII.SetFocus
    End If
    GravarContador
End Sub
Private Sub TxtCrcValidade_GotFocus()
    TxtCrcValidade.SelStart = 0
    TxtCrcValidade.SelLength = Len(TxtCrcValidade)
    TxtCrcValidade.BackColor = &H80000016
End Sub
Private Sub TxtCrcValidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcValidade_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCrcValidade_LostFocus()
    TxtCrcValidade.BackColor = &H80000005
    If Len(TxtCrcValidade) <> 0 Then
        Set Foco = Me.TxtCrcValidade
        TxtCrcValidade = MFormat(TxtCrcValidade, "##/##/####")
        CrcValidade = MDataPri(TxtCrcValidade)
    End If
    GravarContador
End Sub
Private Sub TxtCrcValidadeContabilistaII_GotFocus()
    TxtCrcValidadeContabilistaII.SelStart = 0
    TxtCrcValidadeContabilistaII.SelLength = Len(TxtCrcValidadeContabilistaII)
    TxtCrcValidadeContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtCrcValidadeContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcValidadeContabilistaII_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCrcValidadeContabilistaII_LostFocus()
    TxtCrcValidadeContabilistaII.BackColor = &H80000005
    If Len(TxtCrcValidadeContabilistaII) <> 0 Then
        Set Foco = Me.TxtCrcValidadeContabilistaII
        TxtCrcValidadeContabilistaII = MFormat(TxtCrcValidadeContabilistaII, "##/##/####")
        CrcValidadeContabilistaII = MDataPri(TxtCrcValidadeContabilistaII)
    End If
    GravarContador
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
    GravarContador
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
            MsgBox "Cep Não Cadastrado", vbExclamation, "Atenção!!!"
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
    GravarContador
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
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
    GravarContador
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
    GravarContador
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
    GravarContador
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
    GravarContador
End Sub
Private Sub TxtFoneContabilistaII_GotFocus()
    TxtFoneContabilistaII.SelStart = 0
    TxtFoneContabilistaII.SelLength = Len(TxtFoneContabilistaII)
    TxtFoneContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtFoneContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFoneContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFoneContabilistaII_LostFocus()
    TxtFoneContabilistaII.BackColor = &H80000005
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
    GravarContador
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
    GravarContador
End Sub
Private Sub TxtEMailContabilistaII_GotFocus()
    TxtEmailContabilistaII.SelStart = 0
    TxtEmailContabilistaII.SelLength = Len(TxtEmailContabilistaII)
    TxtEmailContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtEMailContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEMailContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEMailContabilistaII_LostFocus()
    TxtEmailContabilistaII.BackColor = &H80000005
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
    GravarContador
End Sub
Private Sub TxtQualificacaoContabilistaII_GotFocus()
    TxtQualificacaoContabilistaII.SelStart = 0
    TxtQualificacaoContabilistaII.SelLength = Len(TxtQualificacaoContabilistaII)
    TxtQualificacaoContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaoContabilistaII_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaoContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaoContabilistaII_LostFocus()
    TxtQualificacaoContabilistaII.BackColor = &H80000005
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
    GravarContador
End Sub
Private Sub TxtQualificacaoCodContabilistaII_GotFocus()
    TxtQualificacaoCodContabilistaII.SelStart = 0
    TxtQualificacaoCodContabilistaII.SelLength = Len(TxtQualificacaoCodContabilistaII)
    TxtQualificacaoCodContabilistaII.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaoCodContabilistaII_KeyDown(KeyCodContabilistaIIe As Integer, Shift As Integer)
    If KeyCodContabilistaIIe = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCodContabilistaIIe = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaoCodContabilistaII_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaoCodContabilistaII_LostFocus()
    TxtQualificacaoCodContabilistaII.BackColor = &H80000005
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
    GravarContador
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
    GravarContador
End Sub
'****************************************************************************************************************************
'************************************* SOCIOS *******************************************************************************
'****************************************************************************************************************************
Private Sub TxtSocio_GotFocus()
    TxtSocio.SelStart = 0
    TxtSocio.SelLength = Len(TxtSocio)
    TxtSocio.BackColor = &H80000016
End Sub
Private Sub TxtSocio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSocio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSocio_LostFocus()
    TxtSocio.BackColor = &H80000005
End Sub
Private Sub TxtSocioCnpj_GotFocus()
    TxtSocioCnpj.SelStart = 0
    TxtSocioCnpj.SelLength = Len(TxtSocioCnpj)
    TxtSocioCnpj.BackColor = &H80000016
End Sub
Private Sub TxtSocioCnpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSocioCnpj_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSocioCnpj_LostFocus()
    TxtSocioCnpj.BackColor = &H80000005
    If Len(TxtSocioCnpj) <> 0 Then
        TxtSocioCnpj = PFormat(TxtSocioCnpj, "{##############}")
        MsgInvCgcCpf = True
        GetCgcCpf = TxtSocioCnpj
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtSocioCnpj.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub ListaSocio_DblClick()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cnpj = " + MSqlStr(Right(ListaSocio.List(ListaSocio.ListIndex), 14)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispSocios
End Sub
Private Sub CmdSocioAdd_Click()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cnpj = " + MSqlStr(TxtSocioCnpj) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContSpedSocio (Empresa,Nome,Cnpj) VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtSocio) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtSocioCnpj) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispSocios
End Sub
Private Sub DispSocios()
    ListaSocio.Clear
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedSocio" + Chr(13)
    SQL = SQL + " WHERE Nome IS NULL OR Cnpj IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Ms = MLeftSt(TblCons("Nome"), 50)
           Ms = Ms + TblCons("Cnpj")
           ListaSocio.AddItem (Ms)
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    TxtSocio = ""
    TxtSocioCnpj = ""
    TxtSocios = CStr(ListaSocio.ListCount)
End Sub
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Private Sub CmdImpOK_Click()
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If TxtResultado = "" Then
        MsgBox "Conta Resultado Não Cadastrada", vbExclamation, "Atenção"
        TxtResultado.SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
    GravarContador
    '****************************************************************************************************************************
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    If TxtNumLiv = "" Then TxtNumLiv.SetFocus: Exit Sub
    If TxtNire = "" Then TxtNire.SetFocus: Exit Sub
    If TxtAbertura = "" Then TxtAbertura.SetFocus: Exit Sub
    If TxtPorte = "" Then TxtPorte.SetFocus: Exit Sub
    If TxtResultado = "" Then TxtResultado.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    FraPrincipal.Enabled = False
    '****************************************************************************************************************************
    StartWait = True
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
    SQL = "SELECT * FROM CadMunicipio WHERE Nome = " + MSqlStr(TblConsContadorCep("Nome")) + " AND UF = " + MSqlStr(TblConsContadorCep("UF"))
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
    R0035 = 0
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
    RI157 = 0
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
    RJ200 = 0
    RJ210 = 0
    RJ215 = 0
    RJ800 = 0
    RJ801 = 0
    RJ900 = 0
    RJ930 = 0
    RJ932 = 0
    RJ990 = 0
    T1 = 1
    T9 = 1
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 410
    
    '****************************************************************************************************************************
    XTermometro.Visible = True: LblLinha.Visible = True
   '******************************************************************************************************************************
   '********************************************** QUICKACCESS *******************************************************************
   '******************************************************************************************************************************
   Master = False
  'Master = True   ' carai
   If Desenvolvimento = True And Master = True Then ' CARAI
   If Master = True Then
    '*****************************************************************************************************************************
    Registro_0000
    Registro_0001
    Registro_0007
    If OptCentralizado(1) = True Then
        Registro_0020
    End If
    If MVal(TxtSocios) <> 0 Then
       ''                                                                                                                                             'Registro_0035
       ''                                                                                                                                             'END IF
       ''        Registro_0150   ' PARTICIPANTE NÃO MANDAR
       ''        Registro_0180   ' RELACIONAMENTO DO PARTICIPANTE NÃO MANDAR
       ''                                                                                                                                             'Registro_0990
       ''                                                                                                                                             'Registro_I001
       ''                                                                                                                                             'Registro_I010
       ''                                                                                                                                             'Registro_I012
       ''                                                                                                                                             'Registro_I015
       ''        Registro_I020    'DADOS AUXILIARES NAO MANDAR
       ''                                                                                                                                             'Registro_I030
       '         Registro_I050                                                                                                                        'I051 O052 Filho
       ''                                                                                                                                             'Registro_I075
       ''        Registro_I100    'C.CUSTO NAO MANDAR
               Registro_I150    'I155 É FILHO
       ''        Registro_I200    'I250 É FILHO
       ''                                                                                                                                             'Registro_I300
       ''      Registro_I350    'I355 É FILHO
       ''      Registro_I500    'I510 É FILHO  RAZAO AUXILIAR NÃO MANDAR
       ''      Registro_I550    'I555 É FILHO  RAZAO AUXILIAR NÃO MANDAR
       ''                                                                                                                                             'Registro_I990
       ''                                                                                                                                             'Registro_J001
       
       
       
       
       
    Registro_I990
    Registro_J001
    If OptPeriodo(0).Value = True Then
        AcDat = TxtDataTermino
    Else
        AcDat = Format("31/03/20" + Right(TxtDataTermino, 2), "MMYY")
    End If
'    If OptPeriodo(0).Value = True Then
'        Registro_J005
'        Registro_J100
'        Registro_J150
'        Registro_J210_Carregar
'        Registro_J200
'        Registro_J215
'        Registro_J800
'    Else
'        DataTrimInicio = "01/01/20" + Right(TxtDataTermino, 2)
'        DataTrimTermino = "31/03/20" + Right(TxtDataTermino, 2)
'        Registro_J005
'        Registro_J100
'        Registro_J150
'        Registro_J210_Carregar
'        Registro_J200
'        Registro_J215
'        Registro_J800
'
'        DataTrimInicio = "01/04/20" + Right(TxtDataTermino, 2)
'        DataTrimTermino = "30/06/20" + Right(TxtDataTermino, 2)
'        Registro_J005
'        Registro_J100
'        Registro_J150
'        Registro_J210_Carregar
'        Registro_J200
'        Registro_J215
'        Registro_J800
'
'        DataTrimInicio = "01/07/20" + Right(TxtDataTermino, 2)
'        DataTrimTermino = "30/09/20" + Right(TxtDataTermino, 2)
'        Registro_J005
'        Registro_J100
'        Registro_J150
'        Registro_J210_Carregar
'        Registro_J200
'        Registro_J215
'        Registro_J800
'
'        DataTrimInicio = "01/10/20" + Right(TxtDataTermino, 2)
'        DataTrimTermino = "31/12/20" + Right(TxtDataTermino, 2)
'        Registro_J005
'        Registro_J100
'        Registro_J150
'        Registro_J210_Carregar
'        Registro_J200
'        Registro_J215
'        Registro_J800
'      End If
        If ChkJAnual.Value = 1 Then
            '-------------------------------------------------------
            ' DESCARREGAR O ANUAL
            '-------------------------------------------------------
            OptPeriodo(0).Value = True
            '-------------------------------------------------------
            DataTrimInicio = "01/01/20" + Right(TxtDataTermino, 2)
            DataTrimTermino = "31/12/20" + Right(TxtDataTermino, 2)
            '-------------------------------------------------------
    
            '-------------------------------------------------------
            Registro_J005
            Registro_J100
            Registro_J150
            Registro_J210_Carregar
            Registro_J200
            Registro_J215
            Registro_J800
            '-------------------------------------------------------
            OptPeriodo(1).Value = True
            '-------------------------------------------------------
        End If
        
    End If
    
''    If OptFinalidade(1).Value = True Then
''       Registro_J801
''    End If
    
    Registro_J900
    Registro_J930
    Registro_J990
    '****************************************************************************************************************************
    Registro_9001
    '****************************************************************************************************************************

        '****************************************************************************************************************************
        Me.Caption = Titulo
        '****************************************************************************************************************************
        Close
        '*************************************************************************************************************************
        RetVal = Shell("NOTEPAD.EXE " + ArqTmp, vbMaximizedFocus)
        '*************************************************************************************************************************
        End
        '*************************************************************************************************************************
     End If
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
   'If Desenvolvimento = True Then GoTo 777
    Registro_0000
    Registro_0001
    Registro_0007
    If OptCentralizado(1) = True Then
        Registro_0020
    End If
    If MVal(TxtSocios) <> 0 Then
            Registro_0035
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
    If OptPeriodo(0).Value = True Then
        AcDat = TxtDataTermino
    Else
        AcDat = Format("31/03/20" + Right(TxtDataTermino, 2), "MMYY")
    End If
    If OptPeriodo(0).Value = True Then
        Registro_J005
        Registro_J100
        Registro_J150
        Registro_J210_Carregar
        Registro_J200
        Registro_J215
        Registro_J800
    Else
        DataTrimInicio = "01/01/20" + Right(TxtDataTermino, 2)
        DataTrimTermino = "31/03/20" + Right(TxtDataTermino, 2)
        Registro_J005
        Registro_J100
        Registro_J150
        Registro_J210_Carregar
        Registro_J200
        Registro_J215
        Registro_J800

        DataTrimInicio = "01/04/20" + Right(TxtDataTermino, 2)
        DataTrimTermino = "30/06/20" + Right(TxtDataTermino, 2)
        Registro_J005
        Registro_J100
        Registro_J150
        Registro_J210_Carregar
        Registro_J200
        Registro_J215
        Registro_J800

        DataTrimInicio = "01/07/20" + Right(TxtDataTermino, 2)
        DataTrimTermino = "30/09/20" + Right(TxtDataTermino, 2)
        Registro_J005
        Registro_J100
        Registro_J150
        Registro_J210_Carregar
        Registro_J200
        Registro_J215
        Registro_J800

        DataTrimInicio = "01/10/20" + Right(TxtDataTermino, 2)
        DataTrimTermino = "31/12/20" + Right(TxtDataTermino, 2)
        Registro_J005
        Registro_J100
        Registro_J150
        Registro_J210_Carregar
        Registro_J200
        Registro_J215
        Registro_J800
        
        If ChkJAnual.Value = 1 Then
            '-------------------------------------------------------
            ' DESCARREGAR O ANUAL
            '-------------------------------------------------------
            OptPeriodo(0).Value = True
            '-------------------------------------------------------
            DataTrimInicio = "01/01/20" + Right(TxtDataTermino, 2)
            DataTrimTermino = "31/12/20" + Right(TxtDataTermino, 2)
            '-------------------------------------------------------
    
            '-------------------------------------------------------
            Registro_J005
            Registro_J100
            Registro_J150
            Registro_J210_Carregar
            Registro_J200
            Registro_J215
            Registro_J800
            '-------------------------------------------------------
            OptPeriodo(1).Value = True
            '-------------------------------------------------------
        End If
        
    End If
    
    If OptFinalidade(1).Value = True Then
       Registro_J801
    End If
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
    Unload Me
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
    Print #1, TblConsEmpresa("IE"); "|";                                                                                         '08-IE
    Print #1, CodigoMunicipio; "|";                                                                                              '09-COD.MUNICIPIO
    Print #1, "|";                                                                                                               '10-I.MUNICIPAL
    Print #1, "|";                                                                                                               '11-INDICADOR DE SITUAÇÃO ESPECIAL
    Print #1, TxtAbertura; "|";                                                                                                  '12-INDICADOR DE SITUAÇÃO ABERTURA
    If MNull(TxtNire) = "" Then
        Print #1, "0"; "|";                                                                                                      '13-NIRE (0-NAO 1-SIM)
    Else
        Print #1, "1"; "|";
    End If
    If OptFinalidade(0).Value = True Then Print #1, "0"; "|";                                                                    '14-FINALIDADE
    If OptFinalidade(1).Value = True Then Print #1, "1"; "|";
    If OptFinalidade(2).Value = True Then Print #1, "3"; "|";
    Print #1, TxtHash; "|";                                                                                                      '15-COD_HASH
    Print #1, "0"; "|"; ;                                                                                                        '16-INDICADOR DE GRANDE PORTE (0)-NÃO AUDITADA
    Print #1, TxtPorte; "|";                                                                                                     '17-PORTE
    Print #1, "|";                                                                                                               '18-DEIXAR NULO - SÓ PREENCHER PARA SÓCIOS SCP
    Print #1, "N"; "|";                                                                                                          '19-MOEDA FUNCIONAL
    Print #1, "N"; "|";                                                                                                          '20-INDICADOR ESCRITURAÇÃO CONSOLIDADA
    If OptCentralizado(0).Value = True Then
       Print #1, "0"; "|";                                                                                                       '21-0-ESCRITURAÇÃO CENTRALIZADA/1-DESCENTRALIZADA
    Else
       Print #1, "1"; "|";
    End If
    If ChkI157.Value = 0 Then
        Print #1, "0"; "|";                                                                                                      '22-0-NÃO HOUVE MUDANÇA NO PLANO DE CONTAS/1-HOUVE MUDANÇA
    Else
        Print #1, "1"; "|";
    End If
    If OptLucro(0).Value = True Then
       Print #1, "1"; "|"                                                                                                        '23-1-LUCRO REAL/2-PRESUMIDO
    Else
       Print #1, "2"; "|"
    End If
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0000 = R0000 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    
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
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0035()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0035 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0035"
    LblMns.Caption = "REGISTRO 0035": DoEvents
     '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedSocio"
    SQL = SQL + " ORDER BY Cnpj"
    Set TblCons_0035 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_0035.EOF) Then
        TblCons_0035.MoveFirst
        While Not (TblCons_0035.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0035"; "|";                                                                                                       '01-Tipo
            Print #1, PFormat(TblCons_0035("Cnpj"), "{##############}"); "|";                                                            '02-Identificação
            Print #1, "|"                                                                                                                '03-Descição do SCP
            '********************************************************************************************************************
            R0 = R0 + 1
            R0035 = R0035 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_0035.MoveNext
        Wend
    End If
    Set TblCons_0035 = Nothing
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
    Print #1, "G"; "|";                                                                                                          '02-TIPO DO DIARIO
    Print #1, "9.00"; "|"                                                                                                        '03-VERSÃO DO LAYOUT
    RI = RI + 1
    RI010 = RI010 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    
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
    XTermometro.Value = XTermometro.Value + 1
    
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
    Print #1, "|";
    Print #1, "I030"; "|";                                                                                                       '01-TIPO
    Print #1, "TERMO DE ABERTURA"; "|";                                                                                          '02-FIXO
    Print #1, Trim(TxtNumLiv); "|";                                                                                              '03-NUMERO DE ORDEM
    Print #1, "LIVRO DIÁRIO"; "|";                                                                                               '04-NATUREZA DO LIVRO
    Print #1, "@@@@@"; "|";                                                                                                      '05-QUANTIDADE DE LINHA ARQUIVO DIGITAL
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '06-NOME EMPRESARIAL
    Print #1, TblConsLivEmpresa("JuntaComercial"); "|";                                                                          '07-JUNTA COMERCIALJUNTA COMERCIAL
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '08-CNPJCPF
    Print #1, Format(TblConsLivEmpresa("DataNire"), "DDMMYYYY"); "|";                                                            '09-DATA DO ARQUIVAMENTO DOS ATOS CONSTITUTIVOS.
    Print #1, Format(TblConsLivEmpresa("UltDataNire"), "DDMMYYYY"); "|";                                                         '10-DATA DO ARQUIVAMENTO CONVERSÃO DA SOCIEDADE
    Print #1, TblConsEmpresaCep("Nome") + "-" + TblConsEmpresaCep("UF"); "|";                                                    '11-MUNICIPIO
    Print #1, Format(MDataUlt(TxtDataTermino), "DDMMYYYY"); "|"                                                                  '12-DATA DE ENCERRAMENTO
    RI = RI + 1
    RI030 = RI030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 1
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I050()
    Dim I052Ant                                                                     As String
    Dim I052OK(9999)                                                                As String
    '*****************************************************************************************************************************
    '********************************************* REGISTRO I050 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I050"
    LblMns.Caption = "REGISTRO I050 - Contas": DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT *"
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        Classificacao," + Chr(13)
    SQL = SQL + "        Descricao," + Chr(13)
    SQL = SQL + "        SpedEcf AS Sped," + Chr(13)
    SQL = SQL + "        Grupo," + Chr(13)
    SQL = SQL + "        Elementar" + Chr(13)
    SQL = SQL + "        FROM ContPlano" + Chr(13)
    SQL = SQL + "        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "        AND   SpedEcf IS NOT NULL " + Chr(13)
    SQL = SQL + "        UNION " + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        '7'                                        AS Classificacao," + Chr(13)
    SQL = SQL + "        'RESULTADO'                                AS Descricao," + Chr(13)
    SQL = SQL + "        '3.01.01'                            AS Sped," + Chr(13)
    SQL = SQL + "        '7'                                        AS Grupo," + Chr(13)
    SQL = SQL + "        'B'                                        AS Elementar" + Chr(13)
    SQL = SQL + "        FROM DUAL" + Chr(13)
    SQL = SQL + "        UNION " + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        '71'                                       AS Classificacao," + Chr(13)
    SQL = SQL + "        'RESULTADO DO EXERCICIO'                   AS Descricao," + Chr(13)
    SQL = SQL + "        '3.01.01'                            AS Sped," + Chr(13)
    SQL = SQL + "        '71'                                       AS Grupo," + Chr(13)
    SQL = SQL + "        'B'                                        AS Elementar" + Chr(13)
    SQL = SQL + "        FROM DUAL" + Chr(13)
    SQL = SQL + "        UNION " + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        '7101'                                     AS Classificacao," + Chr(13)
    SQL = SQL + "        'LUCRO OU PREJUIZO'                        AS Descricao," + Chr(13)
    SQL = SQL + "        '3.01.01'                            AS Sped," + Chr(13)
    SQL = SQL + "        '7101'                                     AS Grupo," + Chr(13)
    SQL = SQL + "        'B'                                        AS Elementar" + Chr(13)
    SQL = SQL + "        FROM DUAL" + Chr(13)
    SQL = SQL + "        UNION " + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        '710101'                                   AS Classificacao," + Chr(13)
    SQL = SQL + "        'LUCRO OU PREJUIZO DO EXERCICIO'           AS Descricao," + Chr(13)
    SQL = SQL + "        '3.01.01'                            AS Sped," + Chr(13)
    SQL = SQL + "        '710101'                                   AS Grupo," + Chr(13)
    SQL = SQL + "        'B'                                        AS Elementar" + Chr(13)
    SQL = SQL + "        FROM DUAL" + Chr(13)
    SQL = SQL + "        UNION " + Chr(13)
    SQL = SQL + "        SELECT " + Chr(13)
    SQL = SQL + "        '71010199999-4'                            AS Classificacao," + Chr(13)
    SQL = SQL + "        'LUCRO OU PREJUIZO DO EXERCICIO'           AS Descricao," + Chr(13)
    SQL = SQL + "        '3.01.01'                            AS Sped," + Chr(13)
    SQL = SQL + "        '710101'                                   AS Grupo," + Chr(13)
    SQL = SQL + "        'E'                                        AS Elementar" + Chr(13)
    SQL = SQL + "        FROM DUAL" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '*****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
   'RegTeste = 0
    '*****************************************************************************************************************************
    Set TblCons_I050 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_I050.EOF) Then
        TblCons_I050.MoveFirst
        While Not (TblCons_I050.EOF)
            '********************************************************************************************************************
           'RegTeste = RegTeste + 1
           'If RegTeste >= 100 Then GoTo 1000
            '********************************************************************************************************************
            I052Ant = ""
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            If Len(TblCons_I050("Grupo")) = 6 Then ALoopIni = 4
            If Len(TblCons_I050("Grupo")) = 4 Then ALoopIni = 3
            If Len(TblCons_I050("Grupo")) = 3 Then ALoopIni = 2
            If Len(TblCons_I050("Grupo")) = 1 Then ALoopIni = 1
            If Left(TblCons_I050("Grupo"), 1) <> "9" Then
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
                If ALoop = 0 Then
                    Natureza = "04"
                Else
                    Natureza = TblCons("Natureza")
                End If
                Set TblCons = Nothing
            Else
                Natureza = "04"
            End If
            '*********************************************************************************************************************
            Print #1, "|";
            Print #1, "I050"; "|";                                                                                                                    '01-Tipo
            Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                                            '02-Data Inclusão
            Print #1, MNull(Natureza); "|";                                                                                                           '03-Codigo Da Natureza
            If TblCons_I050("Elementar") = "E" Then
                Print #1, "A"; "|";                                                                                                                   '04-Sintetica/Analitica
            Else
                Print #1, "S"; "|";
            End If
            If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, "5"; "|";                                                                       '05-Nivel
            If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_I050("Classificacao")) = 1 Then Print #1, "1"; "|";
            Print #1, TblCons_I050("Classificacao"); "|";                                                                                             '06-Conta Analitica
            If Len(TblCons_I050("Classificacao")) = 13 Then Print #1, Left(TblCons_I050("Grupo"), 6); "|";                                            '07-Grupo
            If Len(TblCons_I050("Classificacao")) = 6 Then Print #1, Left(TblCons_I050("Grupo"), 4); "|";
            If Len(TblCons_I050("Classificacao")) = 4 Then Print #1, Left(TblCons_I050("Grupo"), 2); "|";
            If Len(TblCons_I050("Classificacao")) = 2 Then Print #1, Left(TblCons_I050("Grupo"), 1); "|";
            If Len(TblCons_I050("Classificacao")) = 1 Then Print #1, ; "|";
            Print #1, TblCons_I050("Descricao"); "|"                                                                                                  '08-Descricao
            RI = RI + 1
            RI050 = RI050 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            GDmpl = ""
            '*********************************************************************************************************************
            If Len(TblCons_I050("Classificacao")) = 13 Then GDmpl = Left(TblCons_I050("Grupo"), 6)
            If Len(TblCons_I050("Classificacao")) = 6 Then GDmpl = Left(TblCons_I050("Grupo"), 4)
            If Len(TblCons_I050("Classificacao")) = 4 Then GDmpl = Left(TblCons_I050("Grupo"), 2)
            If Len(TblCons_I050("Classificacao")) = 2 Then GDmpl = Left(TblCons_I050("Grupo"), 1)
            '*********************************************************************************************************************
            '************************************* REGISTRO I051 *****************************************************************
            '*********************************************************************************************************************
            If TblCons_I050("Elementar") = "E" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Descricao" + Chr(13)
                SQL = SQL + " FROM ContSpedEcfPlano" + Chr(13)
                SQL = SQL + " WHERE Classificacao =" + MSqlStr(TblCons_I050("Sped")) + Chr(13)
                Set TblCons_I051 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons_I051.EOF) Then
                    Print #1, "|";
                    Print #1, "I051"; "|";                                                                                                            '01-Tipo
                    Print #1, "|";                                                                                                                    '02-CCusto
                    ClasSped = MOcor_Busca(TblCons_I051("Classificacao"), 1, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 2, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 2, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 3, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 3, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 4, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 4, ".")
                    If MOcor_Busca(TblCons_I051("Classificacao"), 5, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 5, ".")
                    If Len(TblCons_I051("Classificacao")) > 13 Then
                        If MOcor_Busca(TblCons_I051("Classificacao"), 6, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 6, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 7, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 7, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 8, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 8, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 9, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 9, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 10, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 10, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 11, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 11, ".")
                        If MOcor_Busca(TblCons_I051("Classificacao"), 12, ".") <> "" Then ClasSped = ClasSped + "." + MOcor_Busca(TblCons_I051("Classificacao"), 12, ".")
                    End If
                    If Right(ClasSped, 1) = "." Then ClasSped = Left(ClasSped, Len(ClasSped) - 1)
                    Print #1, ClasSped; "|"                                                                                                           '03-Conta Referencial
                    '*************************************************************************************************************
                    '***************************** CONTA REFERENCIAL *************************************************************
                    '*************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO I050                         CONTA : " + ClasSped
                    '*************************************************************************************************************
                    RI = RI + 1
                    RI051 = RI051 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '*************************************************************************************************************
                End If
                Set TblCons_I051 = Nothing
                '*****************************************************************************************************************
                '********************************* REGISTRO I052 *****************************************************************
                '*****************************************************************************************************************
                Print #1, "|";
                Print #1, "I052"; "|";                                                                                                                '01-Tipo
                Print #1, "|";                                                                                                                        '02-CCusto CONCentrador
                Print #1, TblCons_I050("Classificacao"); "|"                                                                                          '03-Aglutinador de Balanço
                '*****************************************************************************************************************
                I052Ant = TblCons_I050("Classificacao")
                '*****************************************************************************************************************
                RI = RI + 1
                RI052 = RI052 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '*****************************************************************************************************************
            End If
            DmplOk = False
            '*********************************************************************************************************************
            '************************************* REGISTRO I052DMPL *************************************************************
            '*********************************************************************************************************************
            SQL = " SELECT DISTINCT Redutor,Classificacao" + Chr(13)
            SQL = SQL + " FROM ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND Elementar <> 'B'" + Chr(13)
            SQL = SQL + " AND Redutor IN (" + Chr(13)
            SQL = SQL + "                 SELECT Conta FROM Cont" + DmplDlpa + "Col" + Chr(13)
            SQL = SQL + "                 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                 AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
            SQL = SQL + "                )" + Chr(13)
            SQL = SQL + " AND Classificacao =  " + MSqlStr(TblCons_I050("Classificacao")) + Chr(13)
            '*********************************************************************************************************************
            Set TblCons_I052DMPL = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I052DMPL.EOF) Then
                '*****************************************************************************************************************
                If I052Ant <> TblCons_I052DMPL("Classificacao") Then
                    Print #1, "|";
                    Print #1, "I052"; "|";                                                                                                                '01-Tipo
                    Print #1, "|";                                                                                                                        '02-CCusto CONCentrador
                    Print #1, TblCons_I052DMPL("Classificacao"); "|"                                                                                      '03-Aglutinador de Balanço
                    I052Ant = TblCons_I052DMPL("Classificacao")
                    RI = RI + 1
                    RI052 = RI052 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    DmplOk = True
                End If
            End If
            Set TblCons_I052DMPL = Nothing
            If DmplOk = False And Len(GDmpl) >= 6 Then
                '*****************************************************************************************************************
                SQL = " SELECT MAX(C.Coluna) AS Coluna" + Chr(13)
                SQL = SQL + " FROM Cont" + DmplDlpa + "Col C," + Chr(13)
                SQL = SQL + "      ContPlano P" + Chr(13)
                SQL = SQL + " WHERE C.Empresa = P.Empresa" + Chr(13)
                SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   C.Conta =  P.Redutor" + Chr(13)
                SQL = SQL + " AND   C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   C.MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   C.Conta IN (SELECT Redutor" + Chr(13)
                SQL = SQL + "                   FROM ContPlano" + Chr(13)
                SQL = SQL + "                   WHERE SUBSTR(Classificacao,1," + CStr(Len(GDmpl)) + ") = " + MSqlStr(GDmpl) + Chr(13)
                SQL = SQL + "                  )"
                Set TblCons_Cta = AbreTabela.SqlSELECT(SQL)
                '*****************************************************************************************************************
                If MNull(TblCons_Cta("Coluna")) <> "" Then
                    Print #1, "|";
                    Print #1, "I052"; "|";                                                                                                            '01-Tipo
                    Print #1, "|";                                                                                                                    '02-CCusto CONCentrador
                    Print #1, TblCons_Cta("Coluna"); "|"                                                                                              '03-Aglutinador de Balanço
                    RI = RI + 1
                    RI052 = RI052 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                End If
                '*****************************************************************************************************************
                Set TblCons_Cta = Nothing
            End If
            Set TblCons_I052DMPL = Nothing
           'Close #1: Open ArqTmp For Append As #1 ' QUICKACESS PARA VERIFICAR ENQUANTO TA FAZENDO
             TblCons_I050.MoveNext
         Wend
    End If
    '*****************************************************************************************************************************
1000
    '*****************************************************************************************************************************
    Set TblCons_I050 = Nothing
    '*****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    '*****************************************************************************************************************************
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
Private Sub Registro_I100()
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 1
    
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
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I150()
    '*****************************************************************************************************************************
    '********************************************* REGISTRO I150 *****************************************************************
    '*****************************************************************************************************************************
    MesBase = TxtDataInicio
    While (MesBase <> MDataPrx(TxtDataTermino))
        '*************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I150 "
        LblMns.Caption = "REGISTRO I150 - Saldos Mes :" + MesBase: DoEvents
        '*************************************************************************************************************************
        Print #1, "|";
        Print #1, "I150"; "|";                                                                                                                        '01-Tipo
        Print #1, Format(MDataPri(MesBase), "DDMMYYYY"); "|";                                                                                         '02-Data Inicio
        Print #1, Format(MDataUlt(MesBase), "DDMMYYYY"); "|"                                                                                          '03-Data Termino
        RI = RI + 1
        RI150 = RI150 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '*************************************************************************************************************************
        '***************************************** REGISTRO I155 *****************************************************************
        '*************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO I155"
        LblMns.Caption = "REGISTRO I155 - Saldos Mes :" + MesBase: DoEvents
        '*************************************************************************************************************************
       'If InStr(TblWorkEmp("Fantasia"), "ESAL") = 0 Then
            SQL = " SELECT * FROM ContplanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + " AND   Redutor<>'00000-0'" + Chr(13)
            SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
            SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) <> 0" + Chr(13)
            SQL = SQL + " ORDER BY Classificacao" + Chr(13)
       'Else
       '    If MIf(MesBase, "0124,1224") = False Then
       '        SQL = " SELECT" + Chr(13)
       '        SQL = SQL + " Redutor," + Chr(13)
       '        SQL = SQL + " Empresa," + Chr(13)
       '        SQL = SQL + " MesAno," + Chr(13)
       '        SQL = SQL + " Classificacao," + Chr(13)
       '        SQL = SQL + " Elementar," + Chr(13)
       '        SQL = SQL + " 0 AS SaldoInicial," + Chr(13)
       '        SQL = SQL + " 0 AS Debito," + Chr(13)
       '        SQL = SQL + " 0 AS Credito," + Chr(13)
       '        SQL = SQL + " 0 AS SaldoFinal" + Chr(13)
       '        SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
       '        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       '        SQL = SQL + " AND   MesAno = " + MSqlStr("0124") + Chr(13)
       '        SQL = SQL + " AND   Redutor<>'00000-0'" + Chr(13)
       '        SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
       '        SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) <> 0" + Chr(13)
       '        SQL = SQL + " ORDER BY Classificacao" + Chr(13)
       '    Else
       '        SQL = " SELECT * FROM ContplanoSaldo" + Chr(13)
       '        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       '        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
       '        SQL = SQL + " AND   Redutor<>'00000-0'" + Chr(13)
       '        SQL = SQL + " AND   Elementar = 'E'" + Chr(13)
       '        SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) <> 0" + Chr(13)
       '        SQL = SQL + " ORDER BY Classificacao" + Chr(13)
       '    End If
       'End If
        '*************************************************************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '*************************************************************************************************************************
        Set TblCons_I155 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons_I155.EOF) Then
            TblCons_I155.MoveFirst
            While Not (TblCons_I155.EOF)
                '*****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '*****************************************************************************************************************
                Print #1, "|";
                Print #1, "I155"; "|";                                                                                                                '01-Tipo
                Print #1, TblCons_I155("Classificacao"); "|";                                                                                         '02-Classificacao
                Print #1, "|";                                                                                                                        '03-CCusto
                Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoInicial")), "9999999999#,##")); "|";                                                    '04-SaldoInicial
                Print #1, MDC(TblCons_I155("SaldoInicial")); "|";                                                                                     '05-SaldoInicial D/C
                Print #1, Trim(PFormat(TblCons_I155("Debito"), "9999999999#,##")); "|";                                                               '06-Debito
                Print #1, Trim(PFormat(TblCons_I155("Credito"), "9999999999#,##")); "|";                                                              '07-Credito
                Print #1, Trim(PFormat(Abs(TblCons_I155("SaldoFinal")), "9999999999#,##")); "|";                                                      '08-SaldoFinal
                Print #1, MDC(TblCons_I155("SaldoFinal")); "|"                                                                                        '09-SaldoFinal D/C
                RI = RI + 1
                RI155 = RI155 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '*****************************************************************************************************************
                If ChkI157.Value = 1 And MesBase = TxtDataInicio Then
                    '*************************************************************************************************************
                    '***************************** REGISTRO I157 *****************************************************************
                    '*************************************************************************************************************
                    Me.Caption = "Processando : REGISTRO I157"
                    LblMns.Caption = "REGISTRO I157 - Saldos de Transporte de Plano de Contas": DoEvents
                    '*************************************************************************************************************
                    SQL = " SELECT * FROM ContI157" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_I155("Classificacao")) + Chr(13)
                    '*************************************************************************************************************
                    Set TblCons_I157 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons_I157.EOF) Then
                            '*****************************************************************************************************
                            Print #1, "|";
                            Print #1, "I157"; "|";                                                                                                    '01-Tipo
                            Print #1, TblCons_I157("Conta"); "|";                                                                                     '02-Conta
                            Print #1, "|";                                                                                                            '03-CCusto
                            Print #1, Trim(PFormat(Abs(TblCons_I157("SaldoInicial")), "9999999999#,##")); "|";                                        '04-SaldoInicial
                            Print #1, TblCons_I157("DC"); "|"                                                                                         '05-SaldoInicial D/C
                            '*****************************************************************************************************
                            RI = RI + 1
                            RI157 = RI157 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '*****************************************************************************************************
                    End If
                    Set TblCons_I157 = Nothing
                    '*************************************************************************************************************
                End If
                TblCons_I155.MoveNext
            Wend
        End If
        Set TblCons_I155 = Nothing
        '*************************************************************************************************************************
        MesBase = MDataPrx(MesBase)
        '*************************************************************************************************************************
    Wend
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 30
End Sub
Private Sub Registro_I200()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I200"
    LblMns.Caption = "REGISTRO I200 - Lancamentos": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Data,MAX(Registro) AS Registro,Lote,sum(case when Debite = '00000-0' then Valor/2 else case when Credite = '00000-0' then Valor/2 else Valor end end ) as valor FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " GROUP BY Data,Lote" + Chr(13)
    SQL = SQL + " ORDER BY Data,Registro,Lote"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
   'RegTeste = 0
    '****************************************************************************************************************************
    Set TblCons_I200 = AbreTabela.SqlSELECT(SQL)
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
                Print #1, "N"; "|";                                                                                              '05-TIPO (NORMAL/ENCERRAMENTO)
            Else
                Print #1, "E"; "|";
            End If
            Print #1, "|"                                                                                                        '06-DT_LCTO_EXTEMPORANEO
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
            SQL = SQL + " 'D' AS DC," + Chr(13)
            SQL = SQL + " P.Classificacao AS Classificacao," + Chr(13)
            SQL = SQL + " NVL(L.TipoMovimento,'000') AS CodHistorico," + Chr(13)
            SQL = SQL + " L.Historico AS Historico" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE P.Empresa = L.Empresa" + Chr(13)
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.Redutor = L.Debite" + Chr(13)
            SQL = SQL + " AND   L.Debite <> '00000-0'" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr(TblCons_I200("Lote")) + Chr(13)
            SQL = SQL + " AND   L.Data  = " + MSqlDat(TblCons_I200("Data")) + Chr(13)
            SQL = SQL + " UNION " + Chr(13)
            SQL = SQL + " SELECT L.Registro AS Registro," + Chr(13)
            SQL = SQL + " L.Lote AS Lote," + Chr(13)
            SQL = SQL + " L.Valor AS Valor," + Chr(13)
            SQL = SQL + " 'C' AS DC," + Chr(13)
            SQL = SQL + " P.Classificacao AS Classificacao," + Chr(13)
            SQL = SQL + " NVL(L.TipoMovimento,'000') AS CodHistorico," + Chr(13)
            SQL = SQL + " L.Historico AS Historico" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE P.Empresa = L.Empresa" + Chr(13)
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.Redutor = L.Credite" + Chr(13)
            SQL = SQL + " AND   L.Credite <> '00000-0'" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr(TblCons_I200("Lote")) + Chr(13)
            SQL = SQL + " AND   L.Data  = " + MSqlDat(TblCons_I200("Data")) + Chr(13)
            '********************************************************************************************************************
            Termometro1.Value = 0
            Termometro1.Min = 0
            Termometro1.Max = PSqlCount(SQL)
            Termometro1.Visible = True
            '********************************************************************************************************************
            Set TblCons_I250 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_I250.EOF) Then
                TblCons_I250.MoveFirst
                While Not (TblCons_I250.EOF)
                    '************************************************************************************************************
                   'RegTeste = RegTeste + 1
                   'If RegTeste >= 100 Then GoTo 1000
                    '************************************************************************************************************
                    If Termometro1.Max > 50 Then
                        LblMns.Caption = "I200 - Lancamentos : " + Format(TblCons_I200("Data"), "DDMMYYYY") + " Lote : " + TblCons_I200("Lote"): DoEvents
                        Termometro1.Value = Termometro1.Value + 1: DoEvents
                    End If
                    '************************************************************************************************************
                    Print #1, "|";
                    Print #1, "I250"; "|";                                                                                      '01-TIPO
                    Print #1, TblCons_I250("Classificacao"); "|";                                                               '02-CLASSIFICACAO
                    Print #1, "|";                                                                                              '03-CCUSTO
                    Print #1, Trim(PFormat(TblCons_I250("Valor"), "9999999999#,##")); "|";                                      '04-VALOR
                    Print #1, TblCons_I250("DC"); "|";                                                                          '05-D/C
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
                    TblCons_I250.MoveNext
                Wend
            End If
            Set TblCons_I250 = Nothing
            '********************************************************************************************************************
            Termometro1.Visible = False
            '********************************************************************************************************************
            On Error GoTo 1000
            TblCons_I200.MoveNext
        Wend
    End If
    Set TblCons_I200 = Nothing
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    On Error GoTo 0
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 130
    '****************************************************************************************************************************
    Set TblCons_I200 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J200()
    '*****************************************************************************************************************************
    '********************************************* REGISTRO J200 *****************************************************************
    '*****************************************************************************************************************************
   '                                                                                                                                                  'Me.Caption = "Processando : Registro J200"
   '                                                                                                                                                  'LblMns.Caption = "Registro J200-" + UCASE (DmplDlpa) : Doevents
    '*****************************************************************************************************************************
   '                                                                                                                                                  'SQL = " SELECT * FROM   Cont" + DmplDlpa + "Lin" + CHR(13)
   '                                                                                                                                                  'SQL = SQL + " WHERE Empresa = " + MsqlStr (TblWorkEmp ("Empresa"))  + CHR(13)
   '   'SQL = SQL + " AND   Linha <> '001                                                                                                             '" + CHR(13)
   '                                                                                                                                                  'SQL = SQL + " AND   Linha<> (SELECT Max (Linha) FROM   Cont" + DmplDlpa + "Lin" + CHR(13)
   '                                                                                                                                                  'SQL = SQL + "                 WHERE Empresa = " + MsqlStr (TblWorkEmp ("Empresa"))  + CHR(13)
   '                                                                                                                                                  'SQL = SQL + " )"
   '                                                                                                                                                  'SQL = SQL + " ORDER BY Linha"
   '                                                                                                                                                  'SET TblConsJ200 = AbreTabela.SqlSelect (SQL)
   '                                                                                                                                                  'IF NOT (TblConsJ200.Eof) THEN
   '   '                                                                                                                                              'TblConsJ200.MovEfirst
   '   '                                                                                                                                              'WHILE NOT (TblConsJ200.Eof)
   '   '                                                                                                                                              'Print #1,"|";
   '   '        Print #1, "J200"; "|";                                                                                                '01-TIPO
   '   '        Print #1, TblConsJ200("Linha"); "|";                                                                                  '02-CODIGO
   '   '        Print #1, Trim(UCase(TblConsJ200("Descricao"))); "|"                                                                  '03-DESCRICAO
    '*****************************************************************************************************************************
   '   '                                                                                                                                              'Rj = Rj + 1
   '   '                                                                                                                                              'Rj200 = Rj200 + 1
   '   '                                                                                                                                              'R9999 = R9999 + 1
   '   '                                                                                                                                              'AnalisaLinha
    '*****************************************************************************************************************************
   '   '                                                                                                                                              'TblConsJ200.MovENext
   '   '                                                                                                                                              'WEND
   '   '                                                                                                                                              'END IF
   '   '                                                                                                                                              'SET TblConsJ200 = Nothing
    '*****************************************************************************************************************************
    '********************************************* REGISTRO J210 *****************************************************************
    '*****************************************************************************************************************************
    '********************************************* SALDO INICIAL *****************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT Coluna,SUM(Inicial) AS Inicial" + Chr(13)
    SQL = SQL + " FROM (SELECT DISTINCT Coluna, Inicial AS Inicial" + Chr(13)
    SQL = SQL + "         FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped" + Chr(13)
    SQL = SQL + "        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "          AND Linha = '001'" + Chr(13)
    SQL = SQL + "          AND Coluna <>  (SELECT MAX(Coluna) FROM Cont" + DmplDlpa + "Col" + Chr(13)
    SQL = SQL + "                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    '*** CORRECAO BUG1: filtrar o MesAno do periodo. Sem isto MAX(Coluna) pega coluna de outro ano (ex.: 05 de 2022/2023) e a coluna TOTAL nao e excluida (COD_AGL duplicado + J215 corrompido). ***
    If OptPeriodo(0).Value = True Then
        SQL = SQL + "                             AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
    Else
        SQL = SQL + "                             AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
    End If
    SQL = SQL + "      )) A" + Chr(13)
    SQL = SQL + " GROUP BY Coluna" + Chr(13)
    SQL = SQL + " ORDER BY Coluna" + Chr(13)
    Set TblCons_Inic = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Inic.EOF) Then
        TblCons_Inic.MoveFirst
        While Not (TblCons_Inic.EOF)
            SQL = " SELECT" + Chr(13)
            SQL = SQL + "  P.Classificacao,P.Descricao AS Nome,V.Coluna,C.Descricao,SUM(V.Valor) AS Valor" + Chr(13)
            SQL = SQL + "  FROM (" + Chr(13)
            SQL = SQL + "        SELECT DISTINCT Classificacao,Coluna,Valor" + Chr(13)
            SQL = SQL + "        FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped" + Chr(13)
            SQL = SQL + "        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND   Linha = (SELECT MAX(Linha) FROM ContDmplLin" + Chr(13)
            SQL = SQL + "                       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If OptPeriodo(0).Value = True Then
                SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
            Else
                SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
            End If
            SQL = SQL + "                      )" + Chr(13)
            SQL = SQL + "       AND   Coluna = " + MSqlStr(TblCons_Inic("Coluna")) + Chr(13)
            SQL = SQL + "       ) v," + Chr(13)
            SQL = SQL + "       Cont" + DmplDlpa + "Col C ," + Chr(13)
            SQL = SQL + "       contplano P" + Chr(13)
            SQL = SQL + "  WHERE V.Coluna = C.Coluna" + Chr(13)
            SQL = SQL + "  AND   V.classificacao = P.classificacao" + Chr(13)
            If OptPeriodo(0).Value = True Then
                SQL = SQL + "                         AND C.MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
            Else
                SQL = SQL + "                         AND C.MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
            End If
            SQL = SQL + "  AND C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "  AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "  GROUP BY P.Classificacao,p.descricao,V.Coluna,C.Descricao" + Chr(13)
            Set TblConsJ210 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsJ210.EOF) Then
                Descricao = TblConsJ210("Descricao")
                Valor = TblConsJ210("Valor")
                ValorInicial = TblCons_Inic("Inicial")
                ContaClas = TblConsJ210("Classificacao")
                If Len(ContaClas) < 13 Then
                    ContaClas = TblCons_Inic("Coluna")
                End If
                '*****************************************************************************************************************
                Print #1, "|";
                Print #1, "J210"; "|";                                                                                                                '01-Tipo
                If OptDmplDlpa(0).Value = True Then
                    Print #1, "1"; "|";                                                                                                               '02-0-Dlpa  1-Dmpl
                Else
                    Print #1, "0"; "|";
                End If
                '*****************************************************************************************************************
                Print #1, ContaClas; "|";                                                                                                             '03-Aglutinador
                '*****************************************************************************************************************
                Print #1, Descricao; "|";                                                                                                             '04-Descricao
                '*****************************************************************************************************************
                Print #1, Trim(PFormat(Abs(ValorInicial), "9999999999#,##")); "|";                                                                    '05-Saldo Inicial
                '*****************************************************************************************************************
                If ValorInicial < 0 Then Print #1, "D"; "|";                                                                                          '06-Ind.SituACAção
                If ValorInicial >= 0 Then Print #1, "C"; "|";
                '*****************************************************************************************************************
                Print #1, Trim(PFormat(Abs(Valor), "9999999999#,##")); "|";                                                                           '07-Valor
                '*****************************************************************************************************************
                If Valor < 0 Then Print #1, "D"; "|";                                                                                                 '08-Ind.SituACAção
                If Valor >= 0 Then Print #1, "C"; "|";
                '*****************************************************************************************************************
                Print #1, "|"                                                                                                                         '09-Notas ExplicatIvaS RelAtIvaS ÀS deMONStrações ContÁbeis.
                '*****************************************************************************************************************
                SaldoJ215 = ValorInicial - Valor
                '*****************************************************************************************************************
                RJ = RJ + 1
                RJ210 = RJ210 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '*****************************************************************************************************************
                TblCons_Inic.MoveNext
            End If
        Wend
    End If
    Set TblCons_Inic = Nothing
End Sub
Private Sub Registro_J215()
    '*****************************************************************************************************************
    If MVal(SaldoJ215) = 0 Then Exit Sub
    '*****************************************************************************************************************
    SaldoJ215 = -SaldoJ215
    '*****************************************************************************************************************
    Print #1, "|";
    Print #1, "J215"; "|";                                                                                                                '01-Tipo
    Print #1, "001"; "|";                                                                                                                 '02-Cod_Hist_Fat
    If ValorJ215 <= 0 Then
       Print #1, "Lucro Liquido do Exercicio"; "|";                                                                                       '03-Desc_Fat
    Else
       Print #1, "Prejuizo Liquido do Exercicio"; "|";
    End If
    '*****************************************************************************************************************
    Print #1, Trim(PFormat(Abs(SaldoJ215), "9999999999#,##")); "|";                                                                       '04-Valor Fat
    '*****************************************************************************************************************
    Print #1, MDC(MVal(SaldoJ215)); "|"                                                                                                   '05-Ind_DC_Fat
    '*****************************************************************************************************************
    RJ = RJ + 1
    RJ215 = RJ215 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '*****************************************************************************************************************
    Exit Sub


'    SQL = " SELECT DISTINCT Linha,Valor" + Chr(13)
'    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped" + Chr(13)
'    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'    SQL = SQL + " AND   Linha <> '001'" + Chr(13)
'    SQL = SQL + " AND   Linha <> (SELECT MAX(Linha) FROM Cont" + DmplDlpa + "Lin" + Chr(13)
'   'SQL = SQL + " AND   Linha = (SELECT MAX(Linha) FROM Cont" + DmplDlpa + "Lin" + Chr(13)
'    SQL = SQL + "                 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'    If OptPeriodo(0).Value = True Then
'        SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
'    Else
'        SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
'    End If
'    SQL = SQL + "                )" + Chr(13)
'    SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons_Inic("Coluna")) + Chr(13)
'    SQL = SQL + " ORDER BY Linha"
'    Set TblConsJ215 = AbreTabela.SqlSELECT(SQL)
'    If Not (TblConsJ215.EOF) Then
'        TblConsJ215.MoveFirst
'        While Not (TblConsJ215.EOF)
'            ValorJ215 = TblConsJ215("Valor")
'           'ValorJ215 = TblConsJ215("Inicial") - TblConsJ215("Valor")
'            If ValorJ215 <> 0 Then
'                SQL = " SELECT Descricao" + Chr(13)
'                SQL = SQL + " FROM Cont" + DmplDlpa + "Lin" + Chr(13)
'                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'                SQL = SQL + " AND   Linha = " + MSqlStr(TblConsJ215("Linha")) + Chr(13)
'                If OptPeriodo(0).Value = True Then
'                    SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
'                Else
'                    SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
'                End If
'                Set TblConsJ215Desc = AbreTabela.SqlSELECT(SQL)
'                Descricao = TblConsJ215Desc("Descricao")
'                Set TblConsJ215Desc = Nothing
'                '*****************************************************************************************************************
'                Print #1, "|";
'                Print #1, "J215"; "|";                                                                                                                '01-Tipo
'                Print #1, TblConsJ215("Linha"); "|";                                                                                                  '02-Cod_Hist_Fat
'               'Print #1, "LPA"; "|";                                                                                                                 '03-Desc_Fat
'                Print #1, Descricao; "|";                                                                                                             '03-Desc_Fat
'                '*****************************************************************************************************************
'                Print #1, Trim(PFormat(Abs(ValorJ215), "9999999999#,##")); "|";                                                                       '04-Valor Fat
'                '*****************************************************************************************************************
'                Print #1, MDC(MVal(ValorJ215)); "|"                                                                                                   '05-Ind_DC_Fat
'                '*****************************************************************************************************************
'                RJ = RJ + 1
'                RJ215 = RJ215 + 1
'                R9999 = R9999 + 1
'                AnalisaLinha
'                '*****************************************************************************************************************
'            End If
'            TblConsJ215.MoveNext
'        Wend
'    End If
'    Set TblConsJ215 = Nothing
End Sub
Private Sub Registro_I300()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I300 ****************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* NÃO MANDAR *******************************************************************
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    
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
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I300("Data")) + Chr(13)
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao,'C' AS DC FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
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
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_I350()
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    ArqTmp = Replace(UCase(TxtArquivo), "TXT", "TMP")
    Open ArqTmp For Append As #1
    '****************************************************************************************************************************
    '********************************************* REGISTRO I350 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO I350 "
    LblMns.Caption = "SALDOS DA APURAÇÃO": DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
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
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + " UNION " + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_I350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + ") A" + Chr(13)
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
                    SQL = SQL + " ) A" + Chr(13)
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
                            ArqTmp = Replace(UCase(TxtArquivo), "TXT", "TMP")
                            Open ArqTmp For Append As #1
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
    On Error GoTo 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    ArqTmp = Replace(UCase(TxtArquivo), "TXT", "TMP")
    Open ArqTmp For Append As #1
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
    If OptPeriodo(0).Value = True Then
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
    Else
        Print #1, "|";
        Print #1, "J005"; "|";                                                                                               '01-TIPO
        Print #1, Format(DataTrimInicio, "DDMMYYYY"); "|";                                                                   '02-DATA INICIO
        Print #1, Format(DataTrimTermino, "DDMMYYYY"); "|";                                                                  '03-DATA TERMINO
        Print #1, "1"; "|";                                                                                                  '04-1 DEMOSNTRAÇÃO CONTÁBEIS
        Print #1, "|"                                                                                                        '05-CABEÇALHO DA DEMONSTRAÇÃO
        '****************************************************************************************************************************
        RJ = RJ + 1
        RJ005 = RJ005 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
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
    SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND   Classificacao <= " + MSqlStr("29999999999-9") + Chr(13)
    SQL = SQL + " AND   Redutor IN (" + Chr(13)
    SQL = SQL + "                   SELECT Redutor" + Chr(13)
    SQL = SQL + "                   FROM   ContPlanoSaldo" + Chr(13)
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   Elementar = 'E'" + Chr(13)
    SQL = SQL + "                   AND   ABS (SaldoInicial)  + Debito + Credito + ABS (SaldoFinal) <>0" + Chr(13)
    SQL = SQL + "                   AND   SUBSTR (MesAno,3,2) = " + MSqlStr(Right(TxtDataTermino, 2)) + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Redutor" + Chr(13)
    SQL = SQL + "                   FROM   ContPlanoSaldo" + Chr(13)
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   Elementar = 'B'" + Chr(13)
    SQL = SQL + "                   AND   SUBSTR (MesAno,3,2) = " + MSqlStr(Right(TxtDataTermino, 2)) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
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
            '********************************************************************************************************************
           'If Len(TblCons_J100("Classificacao")) = 6 Then Grupo = Left(TblCons_J100("Grupo"), 6): Print #1, Grupo; "|";         '02-COD_AGL
           'If Len(TblCons_J100("Classificacao")) = 4 Then Grupo = Left(TblCons_J100("Grupo"), 4): Print #1, Grupo; "|";
           'If Len(TblCons_J100("Classificacao")) = 2 Then Grupo = Left(TblCons_J100("Grupo"), 2): Print #1, Grupo; "|";
           'If Len(TblCons_J100("Classificacao")) = 1 Then Grupo = Left(TblCons_J100("Grupo"), 1): Print #1, Grupo; "|";
            '********************************************************************************************************************
            Grupo = TblCons_J100("Classificacao")
            '********************************************************************************************************************
            Print #1, TblCons_J100("Classificacao"); "|";
            '********************************************************************************************************************
            If TblCons_J100("Elementar") = "E" Then
                Print #1, "D"; "|";                                                                                              '03-IND_COD_AGL
            Else
                Print #1, "T"; "|";
            End If
            '*********************************************************************************************************************
            If Len(TblCons_J100("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '04-Nivel
            If Len(TblCons_J100("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_J100("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_J100("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_J100("Classificacao")) = 1 Then Print #1, "1"; "|";
            '********************************************************************************************************************
            If Len(TblCons_J100("Classificacao")) = 13 Then Print #1, Left(TblCons_J100("Grupo"), 6); "|";: GDmpl = Left(TblCons_J100("Grupo"), 6)   '05-COD_AGL_SUP
            If Len(TblCons_J100("Classificacao")) = 6 Then Print #1, Left(TblCons_J100("Grupo"), 4); "|";: GDmpl = Left(TblCons_J100("Grupo"), 4)
            If Len(TblCons_J100("Classificacao")) = 4 Then Print #1, Left(TblCons_J100("Grupo"), 2); "|";: GDmpl = Left(TblCons_J100("Grupo"), 2)
            If Len(TblCons_J100("Classificacao")) = 2 Then Print #1, Left(TblCons_J100("Grupo"), 1); "|";: GDmpl = Left(TblCons_J100("Grupo"), 1)
            If Len(TblCons_J100("Classificacao")) = 1 Then Print #1, "|";
            '********************************************************************************************************************
            If Left(TblCons_J100("Classificacao"), 1) = "1" Then
               Print #1, "A"; "|";                                                                                               '06-1 ATIVO   2 PASSIVO
            Else
               Print #1, "P"; "|";
            End If
            '********************************************************************************************************************
            Print #1, TblCons_J100("Descricao"); "|";                                                                            '07-DESCRICAO
            '********************************************************************************************************************
            If OptPeriodo(0).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(TxtDataInicio) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = TblCons("SaldoInicial")
                Set TblCons = Nothing
            Else
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SUM(SaldoInicial) AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(DataTrimInicio, "MMYY")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = TblCons("SaldoInicial")
                Set TblCons = Nothing
            End If
            '********************************************************************************************************************
            Print #1, Trim(PFormat(Abs(SaldoInicial), "9999999999#,##")); "|";                                                    '08-VALOR
            '********************************************************************************************************************
            Print #1, MDC(MVal(SaldoInicial)); "|";                                                                               '09-D/C
            '********************************************************************************************************************
            If OptPeriodo(0).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(TxtDataTermino) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = TblCons("SaldoFinal")
                Set TblCons = Nothing
            Else
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
                SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Grupo)) + ") = " + MSqlStr(Grupo)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = TblCons("SaldoFinal")
                Set TblCons = Nothing
            End If
            '********************************************************************************************************************
            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                        '10-VALOR
            '********************************************************************************************************************
            Print #1, MDC(MVal(SaldoFinal)); "|";                                                                                   '11-D/C
            '********************************************************************************************************************
            Print #1, "|"                                                                                                           '12-NOTAS EXPLICATIVAS RELATIVAS ÀS DEMONSTRAÇÕES CONTÁBEIS.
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
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J150()
    '****************************************************************************************************************************
    Dim MMAA As String
    '****************************************************************************************************************************
    If Left(TxtDataTermino, 2) = "03" Then MMAA = "01"
    If Left(TxtDataTermino, 2) = "06" Then MMAA = "02"
    If Left(TxtDataTermino, 2) = "09" Then MMAA = "03"
    If Left(TxtDataTermino, 2) = "12" Then MMAA = "04"
    '****************************************************************************************************************************
    '********************************************* REGISTRO J150 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J150"
    LblMns.Caption = "REGISTRO J150 - Conta Resultado": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Or (OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03") Then
        '************************************************************************************************************************
        Registro_J150_Saldo
        '************************************************************************************************************************
        LblMns.Caption = "Ajustando Saldos ContPlanoSaldo_J150 ...": DoEvents
        '************************************************************************************************************************
        If OptPeriodo(0).Value = True Then
            If UsuarioBanco = "PG" Then
                SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
                SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
                SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
                SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
                Set TblCons2 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons2.EOF) Then
                   TblCons2.MoveFirst
                   While Not (TblCons2.EOF)
                        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                        SQL = SQL + " SaldoInicial01 = " + MSqlNum(MVal(TblCons2("Credito")) - MVal(TblCons2("Debito"))) + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        TblCons2.MoveNext
                    Wend
                End If
                Set TblCons2 = Nothing
            Else
                SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                SQL = SQL + " @@T.@@SaldoInicial01 = (SELECT SUM(S.Credito-S.Debito)" + Chr(13)
                SQL = SQL + "                     FROM ContPlanoSaldo S" + Chr(13)
                SQL = SQL + "                     WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
                SQL = SQL + "                     AND   @@T.@@Empresa = S.Empresa" + Chr(13)
                SQL = SQL + "                     AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "                    )" + Chr(13)
                SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
                SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
                SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
                SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "                         )"
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        '************************************************************************************************************************
        If OptPeriodo(1).Value = True Then
            If UsuarioBanco = "PG" Then
                SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
                SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
                SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
                SQL = SQL + "  AND   SUBSTR(MesAno,1,2) IN ('10','11','12')" + Chr(13)
                SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
                Set TblCons2 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons2.EOF) Then
                   TblCons2.MoveFirst
                   While Not (TblCons2.EOF)
                        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                        SQL = SQL + " SaldoInicial01 = " + MSqlNum(MVal(TblCons2("Credito")) - MVal(TblCons2("Debito"))) + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        TblCons2.MoveNext
                    Wend
                End If
                Set TblCons2 = Nothing
            Else
                SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 @@T@@ SET" + Chr(13)
                SQL = SQL + " @@T.@@SaldoInicial01 = (SELECT SUM(S.Credito-S.Debito)" + Chr(13)
                SQL = SQL + "                     FROM ContPlanoSaldo S" + Chr(13)
                SQL = SQL + "                     WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
                SQL = SQL + "                     AND   @@T.@@Empresa = S.Empresa" + Chr(13)
                SQL = SQL + "                     AND   SUBSTR(S.MesAno,1,2) IN ('10','11','12')" + Chr(13)
                SQL = SQL + "                     AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "                    )" + Chr(13)
                SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
                SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
                SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
                SQL = SQL + "                          AND   SUBSTR(X.MesAno,1,2) IN ('10','11','12')" + Chr(13)
                SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
                SQL = SQL + "                         )"
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
            SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,1,2) IN ('01','02','03')" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
            Set TblCons2 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons2.EOF) Then
               TblCons2.MoveFirst
               While Not (TblCons2.EOF)
                    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                    SQL = SQL + " Debito01 = " + MSqlNum(MVal(TblCons2("Debito"))) + "," + Chr(13)
                    SQL = SQL + " Credito01 = " + MSqlNum(MVal(TblCons2("Credito"))) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons2.MoveNext
                Wend
            End If
            Set TblCons2 = Nothing
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 @@T@@ SET" + Chr(13)
            SQL = SQL + " (@@T.@@Debito01,@@T.@@Credito01) = (SELECT SUM(S.Debito),SUM(s.Credito)" + Chr(13)
            SQL = SQL + "                             FROM ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                             WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                             AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,1,2) IN ('01','02','03')" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,1,2) IN ('01','02','03')" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
            SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,1,2) IN ('04','05','06')" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
            Set TblCons2 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons2.EOF) Then
               TblCons2.MoveFirst
               While Not (TblCons2.EOF)
                    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                    SQL = SQL + " Debito02 = " + MSqlNum(MVal(TblCons2("Debito"))) + "," + Chr(13)
                    SQL = SQL + " Credito02 = " + MSqlNum(MVal(TblCons2("Credito"))) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons2.MoveNext
                Wend
            End If
            Set TblCons2 = Nothing
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 @@T@@ SET" + Chr(13)
            SQL = SQL + " (@@T.@@Debito02,@@T.@@Credito02) = (SELECT SUM(S.Debito),SUM(s.Credito)" + Chr(13)
            SQL = SQL + "                             FROM ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                             WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                             AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,1,2) IN ('04','05','06')" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,1,2) IN ('04','05','06')" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
            SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,1,2) IN ('07','08','09')" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
            Set TblCons2 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons2.EOF) Then
               TblCons2.MoveFirst
               While Not (TblCons2.EOF)
                    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                    SQL = SQL + " Debito03 = " + MSqlNum(MVal(TblCons2("Debito"))) + "," + Chr(13)
                    SQL = SQL + " Credito03 = " + MSqlNum(MVal(TblCons2("Credito"))) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons2.MoveNext
                Wend
            End If
            Set TblCons2 = Nothing
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 @@T@@ SET" + Chr(13)
            SQL = SQL + " (@@T.@@Debito03,@@T.@@Credito03) = (SELECT SUM(S.Debito),SUM(s.Credito)" + Chr(13)
            SQL = SQL + "                             FROM ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                             WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                             AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,1,2) IN ('07','08','09')" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,1,2) IN ('07','08','09')" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = " SELECT Empresa,Redutor,SUM(Credito) AS Credito,SUM(Debito) AS Debito" + Chr(13)
            SQL = SQL + "  FROM ContPlanoSaldo" + Chr(13)
            SQL = SQL + "  WHERE (Empresa,Redutor) IN (SELECT Empresa,Redutor FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150)" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,1,2) IN ('10','11','12')" + Chr(13)
            SQL = SQL + "  AND   SUBSTR(MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "  GROUP BY Empresa,Redutor" + Chr(13)
            Set TblCons2 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons2.EOF) Then
               TblCons2.MoveFirst
               While Not (TblCons2.EOF)
                    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 T SET" + Chr(13)
                    SQL = SQL + " Debito04 = " + MSqlNum(MVal(TblCons2("Debito"))) + "," + Chr(13)
                    SQL = SQL + " Credito04 = " + MSqlNum(MVal(TblCons2("Credito"))) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons2("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons2("Redutor")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons2.MoveNext
                Wend
            End If
            Set TblCons2 = Nothing
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 @@T@@ SET" + Chr(13)
            SQL = SQL + " (@@T.@@Debito04,@@T.@@Credito04) = (SELECT SUM(S.Debito),SUM(s.Credito)" + Chr(13)
            SQL = SQL + "                             FROM ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                             WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                             AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,1,2) IN ('10','11','12')" + Chr(13)
            SQL = SQL + "                             AND   SUBSTR(S.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                            )" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,1,2) IN ('10','11','12')" + Chr(13)
            SQL = SQL + "                          AND   SUBSTR(X.MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
            SQL = SQL + "                         )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        LblMns.Caption = "Excluindo Lançamentos Lote 999999/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##") + " ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor" + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If OptPeriodo(0).Value = True Then
           SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/01/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##"), "31/12/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
        End If
        If OptPeriodo(1).Value = True Then
           SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/10/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##"), "31/12/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
        End If
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If OptPeriodo(0).Value = True Then
           SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/01/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##"), "31/12/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
        End If
        If OptPeriodo(1).Value = True Then
           SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/10/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##"), "31/12/20" + PFormat(MVal(Format(TblWorkEmp("Data"), "YY")) - 1, "##")) + Chr(13)
        End If
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " SaldoInicial01 = SaldoInicial01 + " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " SaldoInicial01 = SaldoInicial01 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMns.Caption = "Excluindo Lançamentos Lote 999999/01 ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/01/" + Format(TblWorkEmp("Data"), "YYYY"), "31/03/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Debito01 = Debito01 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Credito01 = Credito01 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMns.Caption = "Excluindo Lançamentos Lote 999999/02 ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/04/" + Format(TblWorkEmp("Data"), "YYYY"), "30/06/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Debito02 = Debito02 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Credito02 = Credito02 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMns.Caption = "Excluindo Lançamentos Lote 999999/03 ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/07/" + Format(TblWorkEmp("Data"), "YYYY"), "30/09/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Debito03 = Debito03 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Credito03 = Credito03 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMns.Caption = "Excluindo Lançamentos Lote 999999/04 ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
        SQL = SQL + " FROM  (" + Chr(13)
        SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Debite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'D'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "                 UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,C.Valor" + Chr(13)
        SQL = SQL + "                 FROM  ContLancamento L,ContLancamentoCCusto C,ContPlano P" + Chr(13)
        SQL = SQL + "                 WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                 AND   L.Credite = P.Redutor" + Chr(13)
        SQL = SQL + "                 AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   DECODE(P.Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",P.Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                 AND   L.Data " + MSqlDatBt("01/10/" + Format(TblWorkEmp("Data"), "YYYY"), "31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
        SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
        SQL = SQL + "                 AND   C.DC = 'C'" + Chr(13)
        SQL = SQL + "                 AND   P.Classificacao >= " + MSqlStr("3") + Chr(13)
        SQL = SQL + "       ) A" + Chr(13)
        SQL = SQL + " GROUP BY Debite,Credite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Debite = TblCons("Debite")
                Credite = TblCons("Credite")
                Valor = TblCons("Valor")
                '****************************************************************************************************************
                If Debite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Debito04 = Debito04 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                If Credite <> "XXXXX-X" Then
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                    SQL = SQL + " Credito04 = Credito04 - " + MSqlNum(Valor) + " " + Chr(13)
                    SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    LblMns.Caption = "Aglutinando Saldos ...": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinalAg01 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoInicialAg02 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoFinalAg02 = Credito01 - Debito01 + Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoInicialAg03 = Credito01 - Debito01 + Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoFinalAg03 =  Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoInicialAg04 = Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoFinalAg04 = Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03 + Credito04 - Debito04" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinalAg01 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoInicialAg02 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoFinalAg02 = Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoInicialAg03 = Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoFinalAg03 = Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoInicialAg04 = Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoFinalAg04 = Credito04 - Debito04" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    LblMns.Caption = "Apurando Lucro ou Prejuizo do Exercício ...": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        '************************************************************************************************************************
        If Left(TxtDataTermino, 2) = "03" Then SQL = " SELECT SUM(SaldoFinalAg01) AS LucroPrejuizo" + Chr(13)
        If Left(TxtDataTermino, 2) = "06" Then SQL = " SELECT SUM(SaldoFinalAg02) AS LucroPrejuizo" + Chr(13)
        If Left(TxtDataTermino, 2) = "09" Then SQL = " SELECT SUM(SaldoFinalAg03) AS LucroPrejuizo" + Chr(13)
        If Left(TxtDataTermino, 2) = "12" Then SQL = " SELECT SUM(SaldoFinalAg04) AS LucroPrejuizo" + Chr(13)
        SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 WHERE Elementar = 'E'"
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        LucroPrejuizo = TblConsSdo("LucroPrejuizo")
        Set TblConsSdo = Nothing
        '************************************************************************************************************************
        If LucroPrejuizo < 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Debito" + MMAA + " = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Credito" + MMAA + " = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        If Left(TxtDataTermino, 2) = "03" Then SQL = SQL + " SaldoFinal" + MMAA + " = SaldoInicial01 - Debito01" + Chr(13)
        If Left(TxtDataTermino, 2) = "06" Then SQL = SQL + " SaldoFinal" + MMAA + " = SaldoInicial01 - Debito01 + Credito01 - Debito02" + Chr(13)
        If Left(TxtDataTermino, 2) = "09" Then SQL = SQL + " SaldoFinal" + MMAA + " = SaldoInicial01 - Debito01 + Credito01 - Debito02 + Credito02 - Debito03" + Chr(13)
        If Left(TxtDataTermino, 2) = "12" Then SQL = SQL + " SaldoFinal" + MMAA + " = SaldoInicial01 - Debito01 + Credito01 - Debito02 + Credito02 - Debito03 + Credito03 - Debito04 + Credito04" + Chr(13)
        SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03" Then
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal01 = SaldoInicial01 - Debito01 + Credito01,"
        SQL = SQL + " SaldoInicial02 = SaldoInicial01 - Debito01 + Credito01"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(SaldoFinalAg01) AS LucroPrejuizo" + Chr(13)
        SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 WHERE Elementar = 'E'"
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        LucroPrejuizo = TblConsSdo("LucroPrejuizo")
        Set TblConsSdo = Nothing
        '************************************************************************************************************************
        If LucroPrejuizo < 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Debito01 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Credito01 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal01 = SaldoInicial01 - Debito01 + Credito01"
        SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/06" Then
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal02 = SaldoInicial02 - Debito02 + Credito02,"
        SQL = SQL + " SaldoInicial03 = SaldoInicial02 - Debito02 + Credito02"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(SaldoFinalAg02) AS LucroPrejuizo" + Chr(13)
        SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 WHERE Elementar = 'E'"
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        LucroPrejuizo = TblConsSdo("LucroPrejuizo")
        Set TblConsSdo = Nothing
        '************************************************************************************************************************
        If LucroPrejuizo < 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Debito02 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Credito02 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal02 = SaldoInicial02 - Debito02 + Credito02"
        SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/09" Then
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal03 = SaldoInicial03 - Debito03 + Credito03,"
        SQL = SQL + " SaldoInicial04 =  SaldoInicial03 - Debito03 + Credito03"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(SaldoFinalAg03) AS LucroPrejuizo" + Chr(13)
        SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 WHERE Elementar = 'E'"
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        LucroPrejuizo = TblConsSdo("LucroPrejuizo")
        Set TblConsSdo = Nothing
        '************************************************************************************************************************
        If LucroPrejuizo < 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Debito03 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Credito03 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal03 = SaldoInicial03 - Debito03 + Credito03"
        SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/12" Then
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal04 = SaldoInicial04 - Debito04 + Credito04"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(SaldoFinalAg04) AS LucroPrejuizo" + Chr(13)
        SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 WHERE Elementar = 'E'"
        Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
        LucroPrejuizo = TblConsSdo("LucroPrejuizo")
        Set TblConsSdo = Nothing
        '************************************************************************************************************************
        If LucroPrejuizo < 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Debito04 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
            SQL = SQL + " Credito04 = " + MSqlNum(Abs(LucroPrejuizo)) + Chr(13)
            SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoFinal04 = SaldoInicial04 - Debito04 + Credito04"
        SQL = SQL + " WHERE Redutor = " + MSqlStr("99999-4") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    LblMns.Caption = "Totalizando Contas Basicas ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 " + Chr(13)
    SQL = SQL + " WHERE Elementar = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Classif = Trim(TblCons("Classificacao"))
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " SUM(SaldoInicial01)   AS SaldoInicial01," + Chr(13)
            SQL = SQL + " SUM(Debito01)         AS Debito01," + Chr(13)
            SQL = SQL + " SUM(Credito01)        AS Credito01," + Chr(13)
            SQL = SQL + " SUM(SaldoFinal01)     AS SaldoFinal01," + Chr(13)
            SQL = SQL + " SUM(SaldoInicial02)   AS SaldoInicial02," + Chr(13)
            SQL = SQL + " SUM(Debito02)         AS Debito02," + Chr(13)
            SQL = SQL + " SUM(Credito02)        AS Credito02," + Chr(13)
            SQL = SQL + " SUM(SaldoFinal02)     AS SaldoFinal02," + Chr(13)
            SQL = SQL + " SUM(SaldoInicial03)   AS SaldoInicial03," + Chr(13)
            SQL = SQL + " SUM(Debito03)         AS Debito03," + Chr(13)
            SQL = SQL + " SUM(Credito03)        AS Credito03," + Chr(13)
            SQL = SQL + " SUM(SaldoFinal03)     AS SaldoFinal03," + Chr(13)
            SQL = SQL + " SUM(SaldoInicial04)   AS SaldoInicial04," + Chr(13)
            SQL = SQL + " SUM(Debito04)         AS Debito04," + Chr(13)
            SQL = SQL + " SUM(Credito04)        AS Credito04," + Chr(13)
            SQL = SQL + " SUM(SaldoFinal04)     AS SaldoFinal04," + Chr(13)
            SQL = SQL + " SUM(SaldoInicialAg01) AS SaldoInicialAg01," + Chr(13)
            SQL = SQL + " SUM(SaldoFinalAg01)   AS SaldoFinalAg01," + Chr(13)
            SQL = SQL + " SUM(SaldoInicialAg02) AS SaldoInicialAg02," + Chr(13)
            SQL = SQL + " SUM(SaldoFinalAg02)   AS SaldoFinalAg02," + Chr(13)
            SQL = SQL + " SUM(SaldoInicialAg03) AS SaldoInicialAg03," + Chr(13)
            SQL = SQL + " SUM(SaldoFinalAg03)   AS SaldoFinalAg03," + Chr(13)
            SQL = SQL + " SUM(SaldoInicialAg04) AS SaldoInicialAg04," + Chr(13)
            SQL = SQL + " SUM(SaldoFinalAg04)   AS SaldoFinalAg04" + Chr(13)
            SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 " + Chr(13)
            SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
            SQL = SQL + " AND   SUBSTR(Classificacao,1," + CStr(Len(Classif)) + ") = " + MSqlStr(Classif)
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsTot.EOF) Then
                SaldoInicial01 = 0: If Not (IsNull(TblConsTot("SaldoInicial01"))) Then SaldoInicial01 = TblConsTot("SaldoInicial01")
                Debito01 = 0: If Not (IsNull(TblConsTot("Debito01"))) Then Debito01 = TblConsTot("Debito01")
                Credito01 = 0: If Not (IsNull(TblConsTot("Credito01"))) Then Credito01 = TblConsTot("Credito01")
                SaldoFinal01 = 0: If Not (IsNull(TblConsTot("SaldoFinal01"))) Then SaldoFinal01 = TblConsTot("SaldoFinal01")
                SaldoInicial02 = 0: If Not (IsNull(TblConsTot("SaldoInicial02"))) Then SaldoInicial02 = TblConsTot("SaldoInicial02")
                Debito02 = 0: If Not (IsNull(TblConsTot("Debito02"))) Then Debito02 = TblConsTot("Debito02")
                Credito02 = 0: If Not (IsNull(TblConsTot("Credito02"))) Then Credito02 = TblConsTot("Credito02")
                SaldoFinal02 = 0: If Not (IsNull(TblConsTot("SaldoFinal02"))) Then SaldoFinal02 = TblConsTot("SaldoFinal02")
                SaldoInicial03 = 0: If Not (IsNull(TblConsTot("SaldoInicial03"))) Then SaldoInicial03 = TblConsTot("SaldoInicial03")
                Debito03 = 0: If Not (IsNull(TblConsTot("Debito03"))) Then Debito03 = TblConsTot("Debito03")
                Credito03 = 0: If Not (IsNull(TblConsTot("Credito03"))) Then Credito03 = TblConsTot("Credito03")
                SaldoFinal03 = 0: If Not (IsNull(TblConsTot("SaldoFinal03"))) Then SaldoFinal03 = TblConsTot("SaldoFinal03")
                SaldoInicial04 = 0: If Not (IsNull(TblConsTot("SaldoInicial04"))) Then SaldoInicial04 = TblConsTot("SaldoInicial04")
                Debito04 = 0: If Not (IsNull(TblConsTot("Debito04"))) Then Debito04 = TblConsTot("Debito04")
                Credito04 = 0: If Not (IsNull(TblConsTot("Credito04"))) Then Credito04 = TblConsTot("Credito04")
                SaldoFinal04 = 0: If Not (IsNull(TblConsTot("SaldoFinal04"))) Then SaldoFinal04 = TblConsTot("SaldoFinal04")
                SaldoInicialAg01 = 0: If Not (IsNull(TblConsTot("SaldoInicialAg01"))) Then SaldoInicialAg01 = TblConsTot("SaldoInicialAg01")
                SaldoFinalAg01 = 0: If Not (IsNull(TblConsTot("SaldoFinalAg01"))) Then SaldoFinalAg01 = TblConsTot("SaldoFinalAg01")
                SaldoInicialAg02 = 0: If Not (IsNull(TblConsTot("SaldoInicialAg02"))) Then SaldoInicialAg02 = TblConsTot("SaldoInicialAg02")
                SaldoFinalAg02 = 0: If Not (IsNull(TblConsTot("SaldoFinalAg02"))) Then SaldoFinalAg02 = TblConsTot("SaldoFinalAg02")
                SaldoInicialAg03 = 0: If Not (IsNull(TblConsTot("SaldoInicialAg03"))) Then SaldoInicialAg03 = TblConsTot("SaldoInicialAg03")
                SaldoFinalAg03 = 0: If Not (IsNull(TblConsTot("SaldoFinalAg03"))) Then SaldoFinalAg03 = TblConsTot("SaldoFinalAg03")
                SaldoInicialAg04 = 0: If Not (IsNull(TblConsTot("SaldoInicialAg04"))) Then SaldoInicialAg04 = TblConsTot("SaldoInicialAg04")
                SaldoFinalAg04 = 0: If Not (IsNull(TblConsTot("SaldoFinalAg04"))) Then SaldoFinalAg04 = TblConsTot("SaldoFinalAg04")
                '************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET " + Chr(13)
                SQL = SQL + " SaldoInicial01 = " + MSqlNum(SaldoInicial01) + "," + Chr(13)
                SQL = SQL + " Debito01 = " + MSqlNum(Debito01) + "," + Chr(13)
                SQL = SQL + " Credito01 = " + MSqlNum(Credito01) + "," + Chr(13)
                SQL = SQL + " SaldoFinal01 = " + MSqlNum(SaldoFinal01) + "," + Chr(13)
                SQL = SQL + " SaldoInicial02 = " + MSqlNum(SaldoInicial02) + "," + Chr(13)
                SQL = SQL + " Debito02 = " + MSqlNum(Debito02) + "," + Chr(13)
                SQL = SQL + " Credito02 = " + MSqlNum(Credito02) + "," + Chr(13)
                SQL = SQL + " SaldoFinal02 = " + MSqlNum(SaldoFinal02) + "," + Chr(13)
                SQL = SQL + " SaldoInicial03 = " + MSqlNum(SaldoInicial03) + "," + Chr(13)
                SQL = SQL + " Debito03 = " + MSqlNum(Debito03) + "," + Chr(13)
                SQL = SQL + " Credito03 = " + MSqlNum(Credito03) + "," + Chr(13)
                SQL = SQL + " SaldoFinal03 = " + MSqlNum(SaldoFinal03) + "," + Chr(13)
                SQL = SQL + " SaldoInicial04 = " + MSqlNum(SaldoInicial04) + "," + Chr(13)
                SQL = SQL + " Debito04 = " + MSqlNum(Debito04) + "," + Chr(13)
                SQL = SQL + " Credito04 = " + MSqlNum(Credito04) + "," + Chr(13)
                SQL = SQL + " SaldoFinal04 = " + MSqlNum(SaldoFinal04) + "," + Chr(13)
                SQL = SQL + " SaldoInicialAg01 = " + MSqlNum(SaldoInicialAg01) + "," + Chr(13)
                SQL = SQL + " SaldoFinalAg01 = " + MSqlNum(SaldoFinalAg01) + "," + Chr(13)
                SQL = SQL + " SaldoInicialAg02 = " + MSqlNum(SaldoInicialAg02) + "," + Chr(13)
                SQL = SQL + " SaldoFinalAg02 = " + MSqlNum(SaldoFinalAg02) + "," + Chr(13)
                SQL = SQL + " SaldoInicialAg03 = " + MSqlNum(SaldoInicialAg03) + "," + Chr(13)
                SQL = SQL + " SaldoFinalAg03 = " + MSqlNum(SaldoFinalAg03) + "," + Chr(13)
                SQL = SQL + " SaldoInicialAg04 = " + MSqlNum(SaldoInicialAg04) + "," + Chr(13)
                SQL = SQL + " SaldoFinalAg04 = " + MSqlNum(SaldoFinalAg04) + " " + Chr(13)
                SQL = SQL + " WHERE Classificacao = " + MSqlStr(Classif)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMns.Caption = "Aglutinando Saldos ...": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoInicialAg01 = SaldoInicial01," + Chr(13)
        SQL = SQL + " SaldoFinalAg01 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoInicialAg02 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoFinalAg02 = Credito01 - Debito01 + Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoInicialAg03 = Credito01 - Debito01 + Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoFinalAg03 =  Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoInicialAg04 = Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoFinalAg04 = Credito01 - Debito01 + Credito02 - Debito02 + Credito03 - Debito03 + Credito04 - Debito04" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
        SQL = SQL + " SaldoInicialAg01 = SaldoInicial01," + Chr(13)
        SQL = SQL + " SaldoFinalAg01 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoInicialAg02 = Credito01 - Debito01," + Chr(13)
        SQL = SQL + " SaldoFinalAg02 = Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoInicialAg03 = Credito02 - Debito02," + Chr(13)
        SQL = SQL + " SaldoFinalAg03 = Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoInicialAg04 = Credito03 - Debito03," + Chr(13)
        SQL = SQL + " SaldoFinalAg04 = Credito04 - Debito04" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    LblMns.Caption = "Eliminando Contas Sem Movimento ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
    SQL = SQL + " WHERE SaldoInicialAg01 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinalAg01 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicialAg02 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinalAg02 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicialAg03 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinalAg03 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicialAg04 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinalAg04 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicial01 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal01 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicial02 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal02 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicial03 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal03 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoInicial04 = 0 " + Chr(13)
    SQL = SQL + " AND   SaldoFinal04 = 0 " + Chr(13)
    SQL = SQL + " AND   Elementar = 'E' " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblMns.Caption = "Ajustando Saldo Inicial e Aglutinado de Saldos Resultado ...": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoInicial01) FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 " + Chr(13)
    SQL = SQL + " WHERE Elementar = " + MSqlStr("E") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SaldoInicial01 = TblCons(0)
   'SaldoInicial01 = 0 ' TEM QUE SER SEMPRE ZERO
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
    SQL = SQL + " SaldoInicial01 = " + MSqlNum(SaldoInicial01) + "," + Chr(13)
    SQL = SQL + " SaldoInicialAg01 = " + MSqlNum(SaldoInicial01) + " " + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Classificacao,1,1) = '7'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblMns.Caption = "Zerando Aglutinções de Saldos Resultado ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 SET" + Chr(13)
   'SQL = SQL + " SaldoInicialAg01 = 0," + Chr(13)
    SQL = SQL + " SaldoFinalAg01 = 0," + Chr(13)
    SQL = SQL + " SaldoInicialAg02 = 0," + Chr(13)
    SQL = SQL + " SaldoFinalAg02 = 0," + Chr(13)
    SQL = SQL + " SaldoInicialAg03 = 0," + Chr(13)
    SQL = SQL + " SaldoFinalAg03 = 0," + Chr(13)
    SQL = SQL + " SaldoInicialAg04 = 0," + Chr(13)
    SQL = SQL + " SaldoFinalAg04 = 0 " + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Classificacao,1,2) = '71'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblMns.Caption = "Gerando J150 ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150"
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCons_J150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_J150.EOF) Then
        TblCons_J150.MoveFirst
        While Not (TblCons_J150.EOF)
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            Print #1, "|";
            Print #1, "J150"; "|";                                                                                                                    '01-Tipo
            '*********************************************************************************************************************
            Print #1, PFormat(Termometro.Value, "#####"); "|";                                                                                        '02-Número de ordem da linha                                                                                                                    '03-Ind_Cod_Ag-TotalIzador
            '*********************************************************************************************************************
            Print #1, TblCons_J150("Classificacao"); "|";                                                                                             '03-Cod.Aglutinacao
            '*********************************************************************************************************************
            If Len(TblCons_J150("Classificacao")) = 13 Then
                Print #1, "D"; "|";                                                                                                                   '04-Ind_Cod_Ag-TotalIzador
            Else
                Print #1, "T"; "|";
            End If
            '*********************************************************************************************************************
            If Len(TblCons_J150("Classificacao")) = 13 Then Print #1, "6"; "|";                                                                       '05-Nivel
            If Len(TblCons_J150("Classificacao")) = 6 Then Print #1, "5"; "|";
            If Len(TblCons_J150("Classificacao")) = 4 Then Print #1, "4"; "|";
            If Len(TblCons_J150("Classificacao")) = 2 Then Print #1, "3"; "|";
            If Len(TblCons_J150("Classificacao")) = 1 Then
                If TblCons_J150("Classificacao") <> "7" Then
                   Print #1, "2"; "|";
                Else
                   Print #1, "1"; "|";
                End If
            End If
            '*********************************************************************************************************************
            If Len(TblCons_J150("Classificacao")) = 13 Then Print #1, Left(TblCons_J150("Grupo"), 6); "|";: GDmpl = Left(TblCons_J150("Grupo"), 6)    '06-Cod_Agl_Sup
            If Len(TblCons_J150("Classificacao")) = 6 Then Print #1, Left(TblCons_J150("Grupo"), 4); "|";: GDmpl = Left(TblCons_J150("Grupo"), 4)
            If Len(TblCons_J150("Classificacao")) = 4 Then Print #1, Left(TblCons_J150("Grupo"), 2); "|";: GDmpl = Left(TblCons_J150("Grupo"), 2)
            If Len(TblCons_J150("Classificacao")) = 2 Then Print #1, Left(TblCons_J150("Grupo"), 1); "|";: GDmpl = Left(TblCons_J150("Grupo"), 1)
            If Len(TblCons_J150("Classificacao")) = 1 Then
                If TblCons_J150("Classificacao") <> "7" Then
                   Print #1, "7"; "|";
                Else
                   Print #1, "|";
                End If
            End If
            '*********************************************************************************************************************
            If OptPeriodo(0).Value = True Then
               Print #1, TblCons_J150("Descricao"); "|";                                                                                              '07-Descricao
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03" Then
               Print #1, TblCons_J150("Descricao"); "-T1|";
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/06" Then
               Print #1, TblCons_J150("Descricao"); "-T2|";
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/09" Then
               Print #1, TblCons_J150("Descricao"); "-T3|";
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/12" Then
               Print #1, TblCons_J150("Descricao"); "-T4|";
            End If
            '*********************************************************************************************************************
            If OptPeriodo(0).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoInicialAg01 AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = MVal(TblCons("SaldoInicial"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoInicialAg01 AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = MVal(TblCons("SaldoInicial"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/06" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoInicialAg02 AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = MVal(TblCons("SaldoInicial"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/09" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoInicialAg03 AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = MVal(TblCons("SaldoInicial"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/12" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoInicialAg04 AS SaldoInicial" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoInicial = MVal(TblCons("SaldoInicial"))
                Set TblCons = Nothing
            End If
            '*********************************************************************************************************************
            If Left(TblCons_J150("Classificacao"), 1) = "7" Then
                If OptPeriodo(0).Value = True Or (OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03") Then
                    If TblCons_J150("Classificacao") = "7" Then
                        Print #1, Trim(PFormat(Abs(SaldoInicial), "9999999999#,##")); "|";                                                            '08-SaldoInicial
                    Else
                        Print #1, Trim(PFormat(0, "9999999999#,##")); "|";
                    End If
                Else
                    Print #1, Trim(PFormat(Abs(SaldoInicial), "9999999999#,##")); "|";
                End If
            Else
                Print #1, Trim(PFormat(Abs(SaldoInicial), "9999999999#,##")); "|";
            End If
            '*********************************************************************************************************************
            If SaldoInicial < 0 Then Print #1, "D"; "|";                                                                                              '09-Ind.Situação
            If SaldoInicial >= 0 Then Print #1, "C"; "|";
            '*********************************************************************************************************************
            If OptPeriodo(0).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoFinalAg" + MMAA + " AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = MVal(TblCons("SaldoFinal"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/03" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoFinalAg01 AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = MVal(TblCons("SaldoFinal"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/06" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoFinalAg02 AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = MVal(TblCons("SaldoFinal"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "30/09" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoFinalAg03 AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = MVal(TblCons("SaldoFinal"))
                Set TblCons = Nothing
            End If
            If OptPeriodo(0).Value = False And Left(DataTrimTermino, 5) = "31/12" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SaldoFinalAg04 AS SaldoFinal" + Chr(13)
                SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_J150("Classificacao"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SaldoFinal = MVal(TblCons("SaldoFinal"))
                Set TblCons = Nothing
            End If
            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                                                          '10-SaldoFinal
            '*********************************************************************************************************************
            If SaldoFinal < 0 Then Print #1, "D"; "|";                                                                                                '11-Ind.Situação
            If SaldoFinal >= 0 Then Print #1, "C"; "|";
            '*********************************************************************************************************************
            Print #1, TblCons_J150("IndSit"); "|";                                                                                                    '12-Ind_Grp_Dre
            Print #1, "|"                                                                                                                             '13-Notas ExplicatIvaS RelAtIvaS ÀS deMONStrações ContÁbeis.
            '*********************************************************************************************************************
            SaldoFinal = 0
            '*********************************************************************************************************************
            RJ = RJ + 1
            RJ150 = RJ150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            TblCons_J150.MoveNext
            '*********************************************************************************************************************
        Wend
    End If
    Set TblCons_J150 = Nothing
    '*****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_J150_Saldo()
        '************************************************************************************************************************
        LblMns.Caption = "Gerando ContPlanoSaldo_J150 ...": DoEvents
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150 (" + Chr(13)
        SQL = SQL + " Empresa           VARCHAR2(2)  ," + Chr(13)
        SQL = SQL + " Redutor           VARCHAR2(7)  ," + Chr(13)
        SQL = SQL + " Descricao         VARCHAR2(50) ," + Chr(13)
        SQL = SQL + " Classificacao     VARCHAR2(13) ," + Chr(13)
        SQL = SQL + " Elementar         VARCHAR2(1)  ," + Chr(13)
        SQL = SQL + " IndSit            VARCHAR2(1)  ," + Chr(13)
        SQL = SQL + " Grupo             VARCHAR2(6)  ," + Chr(13)
        SQL = SQL + " SaldoInicial01    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Debito01          NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Credito01         NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinal01      NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicial02    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Debito02          NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Credito02         NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinal02      NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicial03    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Debito03          NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Credito03         NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinal03      NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicial04    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Debito04          NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Credito04         NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinal04      NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicialAg01  NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinalAg01    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicialAg02  NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinalAg02    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicialAg03  NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinalAg03    NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoInicialAg04  NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " SaldoFinalAg04    NUMBER(16,4) )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldo_J150" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar," + Chr(13)
        SQL = SQL + " IndSit," + Chr(13)
        SQL = SQL + " Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   SUBSTR(Classificacao,1,1) >='3'" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "               AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("99999-0") + "                           AS Redutor," + Chr(13)
        SQL = SQL + MSqlStr("RESULTADO") + "                         AS Descricao," + Chr(13)
        SQL = SQL + MSqlStr("7") + "                                 AS Classificacao," + Chr(13)
        SQL = SQL + MSqlStr("B") + "                                 AS Elementar," + Chr(13)
        SQL = SQL + MSqlStr("R") + "                                 AS IndSit," + Chr(13)
        SQL = SQL + MSqlStr("7") + "                                 AS Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM DUAL" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "               AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("99999-1") + "                           AS Redutor," + Chr(13)
        SQL = SQL + MSqlStr("RESULTADO DO EXERCICIO") + "            AS Descricao," + Chr(13)
        SQL = SQL + MSqlStr("71") + "                                AS Classificacao," + Chr(13)
        SQL = SQL + MSqlStr("B") + "                                 AS Elementar," + Chr(13)
        SQL = SQL + MSqlStr("R") + "                                 AS IndSit," + Chr(13)
        SQL = SQL + MSqlStr("71") + "                                AS Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM DUAL" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "               AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("99999-2") + "                           AS Redutor," + Chr(13)
        SQL = SQL + MSqlStr("LUCRO OU PREJUIZO") + "                 AS Descricao," + Chr(13)
        SQL = SQL + MSqlStr("7101") + "                              AS Classificacao," + Chr(13)
        SQL = SQL + MSqlStr("B") + "                                 AS Elementar," + Chr(13)
        SQL = SQL + MSqlStr("R") + "                                 AS IndSit," + Chr(13)
        SQL = SQL + MSqlStr("7101") + "                              AS Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM DUAL" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "               AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("99999-3") + "                           AS Redutor," + Chr(13)
        SQL = SQL + MSqlStr("LUCRO OU PREJUIZO DO EXERCICIO") + "    AS Descricao," + Chr(13)
        SQL = SQL + MSqlStr("710101") + "                            AS Classificacao," + Chr(13)
        SQL = SQL + MSqlStr("B") + "                                 AS Elementar," + Chr(13)
        SQL = SQL + MSqlStr("R") + "                                 AS IndSit," + Chr(13)
        SQL = SQL + MSqlStr("710101") + "                            AS Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM DUAL" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "               AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("99999-4") + "                           AS Redutor," + Chr(13)
        SQL = SQL + MSqlStr("LUCRO OU PREJUIZO DO EXERCICIO") + "    AS Descricao," + Chr(13)
        SQL = SQL + MSqlStr("71010199999-4") + "                     AS Classificacao," + Chr(13)
        SQL = SQL + MSqlStr("E") + "                                 AS Elementar," + Chr(13)
        SQL = SQL + MSqlStr("R") + "                                 AS IndSit," + Chr(13)
        SQL = SQL + MSqlStr("710101") + "                            AS Grupo," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0 " + Chr(13)
        SQL = SQL + " FROM DUAL" + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Registro_J210_Carregar()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J210 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J210"
    LblMns.Caption = "REGISTRO J210  - " + UCase(DmplDlpa): DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa,Classificacao,'                                                  ' AS Descricao,'000' AS Linha,'00' AS Coluna,' ' AS PosNeg,' ' AS ADCF,' ' AS ATM,SaldoFinal AS Inicial,SaldoFinal AS Valor" + Chr(13)
    SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
    SQL = SQL + " WHERE 1 = 2"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IxContPlanoSaldo_SpedCl ON " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM Cont" + DmplDlpa + "Col" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    If OptPeriodo(0).Value = True Then
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                    Else
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
                    End If
    
   'SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Coluna"
    Set TblConsCol = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCol.EOF) Then
        TblConsCol.MoveFirst
        While Not (TblConsCol.EOF)
            SQL = " SELECT * FROM Cont" + DmplDlpa + "Lin" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    If OptPeriodo(0).Value = True Then
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                    Else
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
                    End If
            
           'SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
            SQL = SQL + " ORDER BY Linha"
            Set TblConsLin = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsLin.EOF) Then
                TblConsLin.MoveFirst
                While Not (TblConsLin.EOF)
                    SQL = " SELECT * FROM Cont" + DmplDlpa + "Cta" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   Linha = " + MSqlStr(TblConsLin("Linha")) + Chr(13)
                    SQL = SQL + " AND   Coluna = " + MSqlStr(TblConsCol("Coluna")) + Chr(13)
                    If OptPeriodo(0).Value = True Then
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                    Else
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
                    End If
                   'SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                    Set TblConsCta = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsCta.EOF) Then
                        TblConsCta.MoveFirst
                        Total = 0
                        While Not (TblConsCta.EOF)
                            '****************************************************************************************************
                            PosNeg = TblConsCta("PosNeg")
                            Conta = TblConsCta("Conta")
                            ADCF = TblConsCta("ADCF")
                            ATM = TblConsCta("ATM")
                            '****************************************************************************************************
                            
'If (OptPeriodo(0).Value = True And atm = "A") Or (OptPeriodo(1).Value = True And atm = "M") Then
                            
                            
                            
                            SQL = " SELECT Classificacao,"
                            SQL = SQL + " Descricao " + Chr(13)
                            SQL = SQL + " FROM ContPlano" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   DECODE(Padrao,'00'," + MSqlStr(TblWorkEmp("Empresa")) + ",Padrao)= " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   Redutor = " + MSqlStr(Conta) + Chr(13)
                            Set TblCons_J210 = AbreTabela.SqlSELECT(SQL)
                            Classificacao = Trim(TblCons_J210("Classificacao"))
                            ClassificacaoGr = CStr(Len(Classificacao))
                            '****************************************************************************************************
                            '****************************************************************************************************
                            '****************************************************************************************************
                            'Mes = Format(TblWorkEmp("Data"), "MM")
                            'Ano = Format(TblWorkEmp("Data"), "YY")
                            If OptPeriodo(0).Value = True Then
                               'Mes = Format(TxtDataTermino, "MM") ' aqui dando erro pegando mesano errado
                               'Ano = Format(TxtDataTermino, "YY")
                                Mes = Format(DataTrimTermino, "MM")
                                Ano = Format(DataTrimTermino, "YY")
                            Else
                                Mes = Format(DataTrimTermino, "MM")
                                Ano = Format(DataTrimTermino, "YY")
                            End If
                            '****************************************************************************************************
                            SQL = " SELECT SUM(ValorInicial) AS  ValorInicial,SUM(Valor) AS Valor" + Chr(13)
                            SQL = SQL + " FROM (" + Chr(13)
                            '*** CORRECAO BUG2: definir ATM pelo periodo (Anual/Trimestral) ANTES de calcular o MesAno do saldo ANTERIOR. ***
                            '*** Antes, na anual o MesAno do DECODE usava ATM da conta (T->out/1025) e o WHERE usava ATM=A (jan/0125): nao batiam e o saldo inicial zerava. ***
                            If OptPeriodo(0).Value = True Then
                                ATM = "A"
                            Else
                                ATM = "T"
                            End If
                            '****************************************************************************************************
                            '********************* ANTERIOR *********************************************************************
                            '****************************************************************************************************
                            If ATM = "A" Then
                               MesAno = "01" + Format(TblWorkEmp("Data"), "YY")
                            End If
                            If ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    MesAno = "01" + Format(TblWorkEmp("Data"), "YY")
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    MesAno = "04" + Format(TblWorkEmp("Data"), "YY")
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    MesAno = "07" + Format(TblWorkEmp("Data"), "YY")
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    MesAno = "10" + Format(TblWorkEmp("Data"), "YY")
                                End If
                            End If
                            If ATM = "M" Then
                                MesAno = Mes + Format(TblWorkEmp("Data"), "YY")
                            End If
                            '****************************************************************************************************
                            SQL = SQL + "       SELECT DECODE(MesAno," + MSqlStr(MesAno) + ",SaldoInicial,0) AS ValorInicial," + Chr(13)
                            '****************************************************************************************************
                            '********************* ANTERIOR *********************************************************************
                            '****************************************************************************************************
                            If ADCF = "A" Then
                                SQL = SQL + "              SUM(SaldoInicial) AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* DEBITO ***********************************************************************
                            '****************************************************************************************************
                            If ADCF = "D" Then
                                SQL = SQL + "              SUM(Debito) AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* CREDITO **********************************************************************
                            '****************************************************************************************************
                            If ADCF = "C" Then
                                SQL = SQL + "              SUM(Credito) AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* FINAL ************************************************************************
                            '****************************************************************************************************
                            If ADCF = "F" Then
                                SQL = SQL + "              SUM(SaldoFinal) AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            SQL = SQL + "       FROM ContPlanoSaldo" + Chr(13)
                            SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + "       AND   Elementar = " + MSqlStr("E") + Chr(13)
                            SQL = SQL + "       AND   SUBSTR(Classificacao,1," + ClassificacaoGr + ") = " + MSqlStr(Classificacao) + Chr(13)
                            '****************************************************************************************************
                            '****************************************************************************************************
                            '****************************************************************************************************
                            If OptPeriodo(0).Value = True Then
                               ATM = "A"
                            Else
                               ATM = "T"
                            End If
                            '****************************************************************************************************
                            '********************* ANTERIOR *********************************************************************
                            '****************************************************************************************************
                            If ADCF = "A" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno = '01??'" + Chr(13)
                            End If
                            If ADCF = "A" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno = '01??'" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno = '04??'" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno = '07??'" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno = '10??'" + Chr(13)
                                End If
                            End If
                            If ADCF = "A" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* DEBITO ***********************************************************************
                            '****************************************************************************************************
                            If ADCF = "D" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno IN ('01??','02??','03??','04??','05??','06??','07??','08??','09??','10??','11??','12??')" + Chr(13)
                            End If
                            If ADCF = "D" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('01??','02??','03??')" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('04??','05??','06??')" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('07??','08??','09??')" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('10??','11??','12??')" + Chr(13)
                                End If
                            End If
                            If ADCF = "D" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* CREDITO **********************************************************************
                            '****************************************************************************************************
                            If ADCF = "C" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno IN ('01??','02??','03??','04??','05??','06??','07??','08??','09??','10??','11??','12??')" + Chr(13)
                            End If
                            If ADCF = "C" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('01??','02??','03??')" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('04??','05??','06??')" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('07??','08??','09??')" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('10??','11??','12??')" + Chr(13)
                                End If
                            End If
                            If ADCF = "C" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* FINAL ************************************************************************
                            '****************************************************************************************************
                            If ADCF = "F" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno = '12??'" + Chr(13)
                            End If
                            If ADCF = "F" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno = '03??'" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno = '06??'" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno = '09??'" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno = '12??'" + Chr(13)
                                End If
                            End If
                            If ADCF = "A" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            SQL = SQL + "       GROUP BY DECODE(MesAno," + MSqlStr(MesAno) + ",SaldoInicial,0)" + Chr(13)
                            '****************************************************************************************************
                            SQL = SQL + "      )" + Chr(13)
                            '****************************************************************************************************
                            SQL = Replace(SQL, "??", Ano)
                            '****************************************************************************************************
                            
                            Set TblConsVlr = AbreTabela.SqlSELECT(SQL)
                            '****************************************************************************************************
                            If PosNeg = "+" Then
                                ValorInicial = TblConsVlr("ValorInicial")
                                Valor = TblConsVlr("Valor")
                            Else
                                ValorInicial = -TblConsVlr("ValorInicial")
                                Valor = -TblConsVlr("Valor")
                            End If
                            '****************************************************************************************************
                            Set TblConsVlr = Nothing
                            '****************************************************************************************************
                            If Abs(ValorInicial) <> 0 Or Abs(Valor) <> 0 Then
                                SQL = " SELECT Descricao FROM Cont" + DmplDlpa + "Lin" + Chr(13)
                                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                                SQL = SQL + " AND   Linha = " + MSqlStr(TblConsLin("Linha"))
                    If OptPeriodo(0).Value = True Then
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                    Else
                        SQL = SQL + "                         AND MesAno = " + MSqlStr(Format(DataTrimTermino, "MMYY")) + Chr(13)
                    End If
                                
                               'SQL = SQL + " AND   MesAno = " + MSqlStr(TxtDataTermino) + Chr(13)
                               'SQL = SQL + " AND   INSTR(Descricao," + MSqlStr("20" + Ano) + ")<>0" + Chr(13)
                                Set TblCons_Desc = AbreTabela.SqlSELECT(SQL)
                                If Not (TblCons_Desc.EOF) Then
                                    Descricao = Trim(UCase(TblCons_Desc("Descricao")))
                                    '************************************************************************************************
                                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContPlanoSaldo_Sped" + Chr(13)
                                    SQL = SQL + " (Empresa,Classificacao,Descricao,Linha,Coluna,PosNeg,ADCF,ATM,Inicial,Valor)" + Chr(13)
                                    SQL = SQL + " VALUES (" + Chr(13)
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(TblCons_J210("Classificacao")) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(Trim(Descricao)) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(TblConsLin("Linha")) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(TblConsCol("Coluna")) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(PosNeg) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(ADCF) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(ATM) + "," + Chr(13)
                                    SQL = SQL + MSqlNum(ValorInicial) + "," + Chr(13)
                                    SQL = SQL + MSqlNum(Valor) + ")" + Chr(13)
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                                Set TblCons_Desc = Nothing
                            End If
                            '****************************************************************************************************
                            TblConsCta.MoveNext
                        Wend
                    End If
                    TblConsLin.MoveNext
                Wend
            End If
            Set TblConsLin = Nothing
            TblConsCol.MoveNext
        Wend
    End If
    Set TblConsCol = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Public Function MIf(ByVal TxtObjeto As String, ByVal Analise As String, Optional ByVal Ou_Entre As String = "O", Optional ByVal Str_Num_Dat As String = "S") As Boolean
   Dim MIfMin As String
   Dim MIfMax As String
    If Left(Ou_Entre, 1) = "O" Then
        If TxtObjeto = "" And InStr(UCase(Analise), UCase("Nulo")) <> 0 Then
            MIf = True
            Exit Function
        End If
        If TxtObjeto <> "" And InStr(Analise, TxtObjeto) <> 0 Then
           MIf = True
        Else
           MIf = False
        End If
        Exit Function
    End If
    If Left(Ou_Entre, 1) = "E" Then
       MIfMin = MLeft(Analise, ",")
       MIfMax = MRight(Analise, ",")
       MIf = False
       If Txt_Vr_Dt = "S" Then
          If TxtCfop >= MIfMin And TxtCfop <= MIfMax Then MIf = True
       End If
       If Txt_Vr_Dt = "N" Then
          If MVal(TxtCfop) >= MVal(MIfMin) And MVal(TxtCfop) <= MVal(MIfMax) Then MIf = True
       End If
       If Txt_Vr_Dt = "D" Then
          If CDate(TxtCfop) >= CDate(MIfMin) And CDate(TxtCfop) <= CDate(MIfMax) Then MIf = True
       End If
       Exit Function
    End If
End Function
Private Sub Registro_J800()
    Dim WW                                                                     As String
    Dim Rtf                                                                    As String
    '****************************************************************************************************************************
    '********************************************* REGISTRO J800 ****************************************************************
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "12" + Format(TblWorkEmp("Data"), "YY") + "A.Rtf"): Per = "Anual"
    Else
        If Mid(DataTrimTermino, 4, 2) = "03" Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "03" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "1o.Trimestre"
        If Mid(DataTrimTermino, 4, 2) = "06" Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "06" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "2o.Trimestre"
        If Mid(DataTrimTermino, 4, 2) = "09" Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "09" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "3o.Trimestre"
        If Mid(DataTrimTermino, 4, 2) = "12" Then ArqRtfBase = UCase("F:\Sped\Contabil\J800\###_" + TblWorkEmp("Empresa") + "12" + Format(TblWorkEmp("Data"), "YY") + ".Rtf"): Per = "4o.Trimestre"
    End If
    '****************************************************************************************************************************
   '001:Demonstração do Resultado Abrangente do Período
   '002:Demonstração dos Fluxos de Caixa
   '003:Demonstração do Valor Adicionado
   '010:Notas Explicativas
   '011:Relatório da Administração
   '012:Parecer dos Auditores
   '099:Outros
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "001")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "001"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "002")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "002"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "003")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "003"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "010")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "010"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "011")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "011"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "012")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "012"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    ArqRtf = Replace(ArqRtfBase, "###", "099")
    '****************************************************************************************************************************
    If ArquivExiste(ArqRtf) Then
        Rtf = ""
        Open ArqRtf For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            Rtf = Rtf + WW
        Wend
        Close #100
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J800"; "|";                                                                                                      '01-TIPO
        Print #1, "099"; "|";                                                                                                       '02-TIPO DOCUMENTO
        Print #1, "|";                                                                                                              '03-DESCRIÇÃO
        Print #1, "|";                                                                                                              '04-HASH RTF-PREENCHIDO AUTOMATICO PELO PVA
        Print #1, Rtf + "|";                                                                                                        '05-ARQUIVO RTF-ANEXADO NO PVA
        Print #1, "J800FIM"; "|"                                                                                                    '06-FIXO ENCERRAMENTO
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ800 = RJ800 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
End Sub
Private Sub Registro_J801()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J900 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J801"; "|";                                                                                                      '01-TIPO
    Print #1, "001"; "|";                                                                                                       '02-TIPO DOC
    Print #1, ; "|";                                                                                                            '03-DESC RTF
    Print #1, MotRetif; "|";                                                                                                    '04 MOTIVO
    Print #1, ; "|";                                                                                                            '05 HASH RTF
    Print #1, "|";                                                                                                              '06 ARQ_RTF
    Print #1, "J801FIM"; "|"                                                                                                    '07-FIXO ENCERRAMENTO
    '************************************************************************************************************************
    RJ = RJ + 1
    RJ801 = RJ801 + 1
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
    Print #1, "J930"; "|";                                                                                                                            '01-Tipo
    Print #1, TxtContabilista; "|";                                                                                                                   '02-Signatario
    Print #1, TxtCnpjCpf; "|";                                                                                                                        '03-Cnpjcpf
    Print #1, TxtQualificacao; "|";                                                                                                                   '04-Qualificação
    Print #1, TxtQualificacaoCod; "|";                                                                                                                '05-Qualificacaocod
    Print #1, TxtCrc; "|";                                                                                                                            '06-Crc
    Print #1, TxtEmail; "|";                                                                                                                          '07-Email Contador
    Print #1, TxtFone; "|";                                                                                                                           '08-Fone Contador
    Print #1, TxtCrcUf; "|";                                                                                                                          '09-Uf Crc
    Print #1, ; TxtCrcUf + "/20" + Right(TxtDataTermino, 2) + "/001|";                                                                                '10-Sequencial Crc Uf/Ano
    Print #1, Replace(TxtCrcValidade, "/", ""); "|";                                                                                                  '11-Crc Validade
    Print #1, "N"; "|"                                                                                                                                '12-Responsavel Legal
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ930 = RJ930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO J930 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J930"; "|";                                                                                                                            '01-Tipo
    Print #1, TxtNomeDiretor; "|";                                                                                                                    '02-Signatario
    Print #1, TxtCpfDiretor; "|";                                                                                                                     '03-Cnpjcpf
    Print #1, TxtQualificacaoDiretor; "|";                                                                                                            '04-Qualificação
    Print #1, TxtQualificacaoCodDiretor; "|";                                                                                                         '05-Qualificacaocod
    Print #1, "|";                                                                                                                                    '06-Crc
    Print #1, "|";                                                                                                                                    '07-Email Contador
    Print #1, "|";                                                                                                                                    '08-Fone Contador
    Print #1, "|";                                                                                                                                    '09-Uf Crc
    Print #1, "|";                                                                                                                                    '10-Sequencial Crc
    Print #1, "|";                                                                                                                                    '11-Crc Validade
    Print #1, "N"; "|"                                                                                                                                '12-Responsavel Legal
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ930 = RJ930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    '********************************************* REGISTRO J930 ****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM   CadEmpresa  WHERE  Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsEmpresaJ930 = AbreTabela.SqlSELECT(SQL)
    EmpresaJ930 = TblConsEmpresaJ930("Nome")
    CnpjJ930 = MFormat(TblConsEmpresaJ930("Cnpj"), "{##############}")
    Set TblConsEmpresaJ930 = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J930"; "|";                                                                                                                            '01-Tipo
    Print #1, EmpresaJ930; "|";                                                                                                                       '02-Signatario
    Print #1, CnpjJ930; "|";                                                                                                                          '03-Cnpjcpf
    Print #1, "PESSOA JURÍDICA(E-CNPJ OU E-PJ)"; "|";                                                                                                 '04-Qualificação
    Print #1, "001"; "|";                                                                                                                             '05-Qualificacaocod
    Print #1, "|";                                                                                                                                    '06-Crc
    Print #1, "|";                                                                                                                                    '07-Email Contador
    Print #1, "|";                                                                                                                                    '08-Fone Contador
    Print #1, "|";                                                                                                                                    '09-Uf Crc
    Print #1, "|";                                                                                                                                    '10-Sequencial Crc
    Print #1, "|";                                                                                                                                    '11-Crc Validade
    Print #1, "S"; "|"                                                                                                                                '12-Responsavel Legal
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ930 = RJ930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    If OptFinalidade(1).Value = True Then
        '************************************************************************************************************************
        '***************************************** REGISTRO J932 ****************************************************************
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "J932"; "|";                                                                                                                        '01-Tipo
        Print #1, TxtContabilistaII; "|";                                                                                                             '02-Signatario
        Print #1, TxtCnpjCpfContabilistaII; "|";                                                                                                      '03-Cnpjcpf
        Print #1, TxtQualificacaoContabilistaII; "|";                                                                                                 '04-Qualificação
        Print #1, TxtQualificacaoCodContabilistaII; "|";                                                                                              '05-Qualificacaocod
        Print #1, TxtCrcContabilistaII; "|";                                                                                                          '06-Crc
        Print #1, TxtEmailContabilistaII; "|";                                                                                                        '07-Email Contador
        Print #1, TxtFoneContabilistaII; "|";                                                                                                         '08-Fone Contador
        Print #1, TxtCrcUfContabilistaII; "|";                                                                                                        '09-Uf Crc
        Print #1, ; TxtCrcUfContabilistaII + "/20" + Right(TxtDataTermino, 2) + "/001|";                                                              '10-Sequencial Crc Uf/Ano
        Print #1, Replace(TxtCrcValidadeContabilistaII, "/", ""); "|"                                                                                 '11-Crc Validade
        '************************************************************************************************************************
        RJ = RJ + 1
        RJ932 = RJ932 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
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
    If R0035 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0035"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0035, "99999999999999")); "|"                                                                    'TOTAL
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
     If RI157 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "I157"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RI157, "99999999999999")); "|"                                                                    'TOTAL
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
    If RJ200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J200"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ210 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J210"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ210, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ215 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J215"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ215, "99999999999999")); "|"                                                                    'TOTAL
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
    If RJ801 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J801"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ801, "99999999999999")); "|"                                                                    'TOTAL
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
    If RJ932 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J932"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RJ932, "99999999999999")); "|"                                                                    'TOTAL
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
    If Linha = LinhaAnalise Then MsgBox "Linha:" + CStr(Linha), vbExclamation, "Atenção!!!"
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If StartWait = True Then Exit Sub
    ServerOk = ""
    ToolTip.Destroy
End Sub


