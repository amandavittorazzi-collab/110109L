VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOperRxSuperusViewEcf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importações de Lançamentos Fiscais-Superus"
   ClientHeight    =   6405
   ClientLeft      =   4290
   ClientTop       =   3030
   ClientWidth     =   11610
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivOperRxSuperusViewEcf.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11610
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11535
      _Version        =   65536
      _ExtentX        =   20346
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
      Begin VB.Frame FraEcf 
         Height          =   6400
         Left            =   11160
         TabIndex        =   47
         Top             =   5940
         Width           =   11700
         Begin VBUProgressBarControl.VBUProgress TermometroEcf 
            Height          =   435
            Left            =   660
            Top             =   4740
            Visible         =   0   'False
            Width           =   10185
            _ExtentX        =   17965
            _ExtentY        =   767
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
            FillColor       =   0
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":030A
            Value           =   50
         End
         Begin VB.Label LblMsnEcf 
            AutoSize        =   -1  'True
            Caption         =   "Ajustando VendaEcf Cupom Item"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   3200
            TabIndex        =   50
            Top             =   2430
            Visible         =   0   'False
            Width           =   4605
         End
         Begin VB.Label LmsMsnEcf 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   5670
            TabIndex        =   49
            Top             =   3500
            Width           =   165
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "AGUARDE"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   48
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1110
            Left            =   3200
            TabIndex        =   48
            Top             =   630
            Width           =   4845
         End
      End
      Begin VB.CheckBox ChkTodosCadastrais 
         Caption         =   "Check1"
         Height          =   225
         Left            =   7500
         TabIndex        =   45
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   240
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Frame FraBlock 
         Height          =   6840
         Left            =   10770
         TabIndex        =   34
         Top             =   5790
         Width           =   11700
         Begin VB.CommandButton CmdBlqSair 
            Caption         =   "&Sair"
            Height          =   800
            Left            =   6105
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":0326
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   4680
            Width           =   5000
         End
         Begin VB.CommandButton CmdBlq 
            Caption         =   "&Liberação Técnica"
            Height          =   800
            Left            =   300
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":0630
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   4680
            Width           =   5000
         End
         Begin VB.ListBox ListaBlq 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1380
            Left            =   1440
            TabIndex        =   37
            Top             =   2550
            Width           =   7750
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Verifique se realmente os Usuários da Lista está fazendo as importações , caso contrario faça liberação técnica"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   975
            Left            =   690
            TabIndex        =   35
            Top             =   630
            Width           =   9795
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "Esta sendo Bloqueado pelo Usuário"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   285
            Left            =   1440
            TabIndex        =   36
            Top             =   2250
            Width           =   7755
         End
      End
      Begin VB.CommandButton CmdLiberar 
         Appearance      =   0  'Flat
         Caption         =   "&Liberação Técnica"
         Height          =   850
         Left            =   6930
         Picture         =   "FrmLivOperRxSuperusViewEcf.frx":0EFA
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5400
         Width           =   2280
      End
      Begin VB.Frame FraEmpresa 
         Height          =   4035
         Left            =   4560
         TabIndex        =   30
         Top             =   120
         Width           =   2900
         Begin VB.ListBox ListaEmpresa 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3630
            Left            =   30
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   32
            Top             =   380
            Width           =   2800
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   225
            Left            =   70
            TabIndex        =   31
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   130
            Width           =   255
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   33
            Top             =   130
            Width           =   2805
         End
      End
      Begin VB.CommandButton CmdExcluir 
         Appearance      =   0  'Flat
         Caption         =   "&Excluir"
         Enabled         =   0   'False
         Height          =   850
         Left            =   2370
         Picture         =   "FrmLivOperRxSuperusViewEcf.frx":17C4
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5400
         Width           =   2280
      End
      Begin VB.ListBox ListaCadastral 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3660
         Left            =   7455
         Style           =   1  'Checkbox
         TabIndex        =   23
         Top             =   480
         Visible         =   0   'False
         Width           =   4035
      End
      Begin VB.CommandButton CmdCadastrais 
         Appearance      =   0  'Flat
         Caption         =   "&Importar Dados Cadastrais"
         Enabled         =   0   'False
         Height          =   850
         Left            =   90
         Picture         =   "FrmLivOperRxSuperusViewEcf.frx":208E
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5400
         Width           =   2280
      End
      Begin VB.CommandButton CmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "&Sair"
         Height          =   850
         Left            =   9210
         Picture         =   "FrmLivOperRxSuperusViewEcf.frx":2398
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5400
         Width           =   2280
      End
      Begin VB.CommandButton CmdOK 
         Appearance      =   0  'Flat
         Caption         =   "&Importar"
         Enabled         =   0   'False
         Height          =   850
         Left            =   4650
         Picture         =   "FrmLivOperRxSuperusViewEcf.frx":26A2
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5400
         Width           =   2280
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4425
         Left            =   150
         TabIndex        =   1
         Top             =   120
         Width           =   4320
         _Version        =   65536
         _ExtentX        =   7620
         _ExtentY        =   7805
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
         Begin VB.Frame FraRegistro 
            BorderStyle     =   0  'None
            Height          =   2145
            Left            =   150
            TabIndex        =   40
            Top             =   2250
            Visible         =   0   'False
            Width           =   4035
            Begin VB.ListBox ListaChave 
               Height          =   1110
               Left            =   2220
               Sorted          =   -1  'True
               TabIndex        =   44
               ToolTipText     =   "DuploClick para Excluir"
               Top             =   870
               Width           =   1665
            End
            Begin VB.CheckBox ChkRegistro 
               Caption         =   "Carregar algumas Chaves Registro"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00008000&
               Height          =   315
               Left            =   150
               TabIndex        =   42
               Top             =   0
               Width           =   3750
            End
            Begin VB.TextBox TxtChave 
               Alignment       =   2  'Center
               Height          =   345
               Left            =   2220
               TabIndex        =   41
               Top             =   480
               Width           =   1665
            End
            Begin VB.Image Image1 
               Height          =   975
               Left            =   180
               Picture         =   "FrmLivOperRxSuperusViewEcf.frx":2F6C
               Stretch         =   -1  'True
               Top             =   900
               Width           =   1875
            End
            Begin VB.Label Label3 
               Caption         =   "Informe a Chave Registro :"
               Height          =   315
               Left            =   200
               TabIndex        =   43
               Top             =   480
               Width           =   1950
            End
         End
         Begin VB.Frame FraCarga 
            BorderStyle     =   0  'None
            Height          =   2265
            Left            =   150
            TabIndex        =   2
            Top             =   100
            Width           =   4035
            Begin VB.CheckBox ChkDenuncia 
               Caption         =   "Denuncia Espontânea"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Left            =   150
               TabIndex        =   28
               Top             =   1920
               Visible         =   0   'False
               Width           =   3800
            End
            Begin VB.CheckBox ChkCadastral 
               Caption         =   "Importar Dados Cadastrais"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   150
               TabIndex        =   24
               Top             =   1680
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "06 - Inventário (Estoque) (LIVESTINV)"
               Enabled         =   0   'False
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
               Index           =   6
               Left            =   150
               TabIndex        =   8
               Top             =   1230
               Visible         =   0   'False
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "05 - Cartões (Débito/Crédito) (CCC)"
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
               Index           =   5
               Left            =   150
               TabIndex        =   7
               Top             =   1020
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "04 - Outras Entradas/Saidas (MIP)"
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
               Index           =   4
               Left            =   150
               TabIndex        =   6
               Top             =   810
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "03 - Vendas e Faturamento   (ECFs) "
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
               Index           =   3
               Left            =   150
               TabIndex        =   5
               Top             =   600
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "02 - Vendas e Faturamento   (PEDIDOS)"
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
               Index           =   2
               Left            =   150
               TabIndex        =   4
               Top             =   390
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "01 - Compras e Entradas Diversas  (GEMS)  "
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
               Index           =   1
               Left            =   150
               TabIndex        =   3
               Top             =   180
               Width           =   3800
            End
            Begin VB.CheckBox ChkLimpar 
               Caption         =   "Limpar e Carregar Novamente os Dados"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   255
               Left            =   150
               TabIndex        =   9
               Top             =   1440
               Value           =   1  'Checked
               Width           =   3800
            End
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   135
            Left            =   630
            Top             =   3930
            Visible         =   0   'False
            Width           =   2985
            _ExtentX        =   5265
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
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":612E
            FillStyle       =   1
            Value           =   50
         End
         Begin VBUProgressBarControl.VBUProgress XTermometro 
            Height          =   405
            Left            =   150
            Top             =   3930
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   714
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
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":614A
            FillStyle       =   1
            Value           =   50
         End
         Begin VB.Image Image4 
            BorderStyle     =   1  'Fixed Single
            Height          =   1515
            Left            =   150
            Picture         =   "FrmLivOperRxSuperusViewEcf.frx":6166
            Stretch         =   -1  'True
            Top             =   210
            Width           =   4020
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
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
            ForeColor       =   &H00000000&
            Height          =   345
            Left            =   150
            TabIndex        =   20
            Top             =   3570
            Visible         =   0   'False
            Width           =   4035
         End
      End
      Begin VB.Frame FraData 
         ForeColor       =   &H000000C0&
         Height          =   900
         Left            =   150
         TabIndex        =   10
         Top             =   4500
         Width           =   11325
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   8400
            MaxLength       =   10
            TabIndex        =   12
            Top             =   350
            Width           =   1150
         End
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   9750
            MaxLength       =   10
            TabIndex        =   14
            Top             =   350
            Width           =   1150
         End
         Begin VB.Label LblMsnEmp 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   120
            TabIndex        =   29
            Top             =   180
            Width           =   7100
         End
         Begin VB.Label LblMsn 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Importações de Lançamentos Fiscais-Superus"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   120
            TabIndex        =   21
            Top             =   510
            Width           =   7095
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   7650
            TabIndex        =   11
            Top             =   400
            Width           =   465
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "à"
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
            Left            =   9600
            TabIndex        =   13
            Top             =   400
            Width           =   90
         End
      End
      Begin Threed.SSCheck ChkFk 
         Height          =   285
         Left            =   4560
         TabIndex        =   46
         Top             =   4230
         Width           =   3345
         _Version        =   65536
         _ExtentX        =   5900
         _ExtentY        =   503
         _StockProps     =   78
         Caption         =   "Analisar Cst(s)"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.76
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label LblDadosCadastrais 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "DADOS CADASTRAIS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   7440
         TabIndex        =   22
         Top             =   240
         Visible         =   0   'False
         Width           =   4035
      End
   End
   Begin VB.Frame FraDenuncia 
      Height          =   645
      Left            =   360
      TabIndex        =   25
      Top             =   2280
      Visible         =   0   'False
      Width           =   4035
      Begin VB.OptionButton OpIncluirDenuncia 
         Caption         =   "Incluir Dados da Denuncia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   150
         MaskColor       =   &H00FF0000&
         TabIndex        =   27
         Top             =   380
         Width           =   3495
      End
      Begin VB.OptionButton OpSomenteDenuncia 
         Caption         =   "Somente Dados da Denuncia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   150
         MaskColor       =   &H00FF0000&
         TabIndex        =   26
         Top             =   140
         Width           =   3735
      End
   End
End
Attribute VB_Name = "FrmLivOperRxSuperusViewEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim EmpresaBase As String
Dim EmpresaTxtChave As String
Dim EmpresaOrigem As Integer
Dim ChkCadastrais As Boolean
Dim TblConsProd As Recordset
Dim vEmpDenunciaOrigem As Long
Dim vEmpDenunciaDes As Integer
Dim RegimeApuracao As Integer
Dim BlqChave(9999) As String
Dim Mensagem As String
Dim ImportacaoCancelada As Boolean
Dim RegApur As String
Dim SimplesCst090 As String
Dim ImportacaoOk As Boolean
Dim IntegracaoSuperus As Boolean
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    DataIni = MDataPri(TblWorkEmp("Data"))
    DataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TabelaDestinatario = "CadDestinatario"
    Else
        TabelaDestinatario = "CadCliente"
    End If
    '****************************************************************************************************************************
    XTermometro.Visible = False
    '****************************************************************************************************************************
    FraEcf.Left = 0
    FraEcf.Top = 0
    FraEcf.Visible = False
    TermometroEcf.Visible = False
    LblMsnEcf.Visible = False
    LmsMsnEcf.BorderStyle = 0
    '****************************************************************************************************************************
    FraBlock.Left = 0
    FraBlock.Top = 0
    FraBlock.Visible = False
    '****************************************************************************************************************************
    FraRegistro.Height = 350
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT RegApur,SimplesCst090 FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegApur = MNull(TblCons("RegApur"))
    SimplesCst090 = MNull(TblCons("SimplesCst090"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT IntegracaoSuperus,IntegracaoSuperusContabil,LogContabil,LogLivro FROM CadEmpresaIntegracao" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    IntegracaoSuperus = MNull(TblCons("IntegracaoSuperus")) = "X"
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM CadEmpresa" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    EmpresaOrigem = 0
    EmpresaOrigem = VinculoEmpresa(TblWorkEmp("Empresa"), "Origem")
    If EmpresaOrigem = 0 Then
        Me.Hide
        MsgBox "Empresa não vinculada no cadastro de empresa, favor verificar. !!!", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    vEmpDenunciaDes = 0
    vEmpDenunciaDes = PFormat(TblWorkEmp("Empresa") + 50, "##")
    vEmpDenunciaOrigem = 0
    vEmpDenunciaOrigem = "50" + CStr(MVal(EmpresaOrigem))
    '****************************************************************************************************************************
    ListaCadastral.Clear
    ListaCadastral.AddItem ("01-CARTÕES DEB/CRED")
    ListaCadastral.AddItem ("02-CEPS ATIVOS")
    ListaCadastral.AddItem ("03-CEPS PADRÃO")
    ListaCadastral.AddItem ("04-DESTINATÁRIOS")
    ListaCadastral.AddItem ("05-EQUIPAMENTOS ECF")
    ListaCadastral.AddItem ("06-FORNECEDORES")
    ListaCadastral.AddItem ("07-OPERADORAS DE CARTÃO")
    ListaCadastral.AddItem ("08-PLANILHAS DE FORMAÇÃO")
    ListaCadastral.AddItem ("09-PRODS X FORNEC PISCOFINS")
    ListaCadastral.AddItem ("10-PRODUTOS")
    ListaCadastral.AddItem ("11-SINCRONIZAR CODPESSOAS")
    '************************************************************************************************************************
    SQL = "SELECT ApenasTributado,NVL(RegApur,'N') AS RegApur FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If TblConsLivEmpresa("RegApur") = "N" Then
        Me.Hide
        MsgBox "Favor informar o Regime de Apuração para esta Empresa", vbExclamation, "Atenção !!!"
        Set TblConsLivEmpresa = Nothing
        FrmLivCadEmpresa.Show
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegimeApuracao = TblCons("RegApur")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoGrupoTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoDepartamentoTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoSetorTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosAtualizaTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosRefTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosRefSeqTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusFornecedorTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusDestinatarioTmp": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If IntegracaoSuperus = True Then
       ChkCadastral.Value = 1
       ChkCadastral.Enabled = False
       
       ChkTipo(1).Visible = False
       ChkTipo(2).Visible = False
       ChkTipo(3).Visible = False
       ChkTipo(4).Visible = False
       ChkTipo(5).Visible = False
       ChkTipo(6).Visible = False
       
       ChkLimpar.Visible = False
       ChkDenuncia.Visible = False
       
       ChkFk.Visible = False
    End If
    '****************************************************************************************************************************
    AnalisarEcf
    '****************************************************************************************************************************
End Sub
Private Sub AnalisarEcf()
    '****************************************************************************************************************************
    Dim Qtd As Double
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    FraEcf.Visible = True
    '****************************************************************************************************************************
    LmsMsnEcf = "ANALISANDO VENDAECFCUPOMITEM ...": DoEvents
    '****************************************************************************************************************************
    'COLOCAR DEMAIS CAMPOS BROSA QUICKACCESS
    SQL = " SELECT COUNT(*) " + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT V.Empresa,V.Data,V.Ecf,V.Registro " + Chr(13)
    SQL = SQL + "       FROM VendaEcf V," + Chr(13)
    SQL = SQL + "            VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   V.Data BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
    SQL = SQL + "       AND   I.Empresa IS NULL" + Chr(13)
    SQL = SQL + "       GROUP BY V.Empresa," + Chr(13)
    SQL = SQL + "                V.Data," + Chr(13)
    SQL = SQL + "                V.Ecf," + Chr(13)
    SQL = SQL + "                V.Registro" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Qtd = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Qtd <> 0 Then
        '************************************************************************************************************************
        LmsMsnEcf = "SELECIONANDO " + CStr(Qtd) + " REGISTRO DA VENDAECFCUPOMITEM ...": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT V.Empresa,V.Data,V.Ecf,V.Registro " + Chr(13)
        SQL = SQL + " FROM VendaEcf V," + Chr(13)
        SQL = SQL + "      VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
        SQL = SQL + " AND   I.Empresa IS NULL" + Chr(13)
        SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Data," + Chr(13)
        SQL = SQL + "          V.Ecf," + Chr(13)
        SQL = SQL + "          V.Registro" + Chr(13)
        SQL = SQL + " ORDER BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Data," + Chr(13)
        SQL = SQL + "          V.Ecf," + Chr(13)
        SQL = SQL + "          V.Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        '************************************************************************************************************************
        TermometroEcf.Min = 0
        TermometroEcf.Value = 0
        TermometroEcf.Max = Qtd
        TermometroEcf.Visible = True
        LblMsnEcf.Visible = True
        '************************************************************************************************************************
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            TermometroEcf.Value = TermometroEcf.Value + 1
            '********************************************************************************************************************
            LmsMsnEcf = "EMPRESA:" + TblCons("Empresa") + "    DATA:" + Format(TblCons("Data"), "DD/MM/YYYY") + "    ECF:" + TblCons("Ecf") + "    REGISTRO:" + TblCons("Registro"): DoEvents
            '********************************************************************************************************************
            SQL = " UPDATE VendaEcfCupomItem SET " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblCons("Empresa")) + "," + Chr(13)
            SQL = SQL + " Data = " + MsqlDat(TblCons("Data")) + "," + Chr(13)
            SQL = SQL + " Ecf = " + MSqlStr(TblCons("Ecf")) + " " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    FraEcf.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkDenuncia_Click()
    If ChkDenuncia.Value = vbChecked Then
        FraDenuncia.Visible = True
    Else
        FraDenuncia.Visible = False
        OpIncluirDenuncia.Value = False
        OpSomenteDenuncia.Value = False
    End If
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma empresa", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If BlqTest(False) = True Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Chave(33000) As String
    '****************************************************************************************************************************
    ImportacaoOk = True
    '****************************************************************************************************************************
    FraCod.Enabled = False
    FraData.Enabled = False
    '****************************************************************************************************************************
    CmdCadastrais.Enabled = False
    CmdOk.Enabled = False
    CmdExcluir.Enabled = False
    CmdCancel.Enabled = False
    cmdLiberar.Enabled = False
    CmdExcluir.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Lst = ListaChave.ListCount - 1
    '****************************************************************************************************************************
    For A = 0 To Lst
        Chave(A) = Mid(ListaChave.List(A), 4)
    Next A
    '****************************************************************************************************************************
    ListaChave.Clear
    '****************************************************************************************************************************
    For A = 0 To Lst
        ListaChave.AddItem (Chave(A))
        Chave(A) = ""
    Next A
    '****************************************************************************************************************************
    ImportacaoCancelada = False
    '****************************************************************************************************************************
    For Emp = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(Emp) = True Then
            EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
            LblMsnEmp.Caption = ListaEmpresa.List(Emp): DoEvents
            '********************************************************************************************************************
            EmpresaOrigem = 0
            EmpresaOrigem = VinculoEmpresa(EmpresaBase, "Origem")
            If EmpresaOrigem = 0 Then
                '****************************************************************************************************************
                Screen.MousePointer = 0
                '****************************************************************************************************************
                Me.Hide
                MsgBox "Empresa não vinculada no cadastro de empresa, favor verificar. !!!", vbExclamation, "Atenção !!!"
                Unload Me
                Exit Sub
            End If
            vEmpDenunciaDes = 0
            vEmpDenunciaDes = PFormat(EmpresaBase + 50, "##")
            vEmpDenunciaOrigem = 0
            vEmpDenunciaOrigem = "50" + CStr(MVal(EmpresaOrigem))
            If ChkTipo(1).Value = 1 Then Tipo = "[GEMS]"
            If ChkTipo(2).Value = 1 Then Tipo = "[VENDAS]"
            If ChkTipo(3).Value = 1 Then Tipo = "[ECFS]"
            If ChkTipo(4).Value = 1 Then Tipo = "[MIP]"
            If ChkTipo(5).Value = 1 Then Tipo = "[CCC]"
            If ChkTipo(6).Value = 1 Then Tipo = "[LIVESTINV]"
            '********************************************************************************************************************
            If ChkTipo(1).Value = 1 Then
                Gems
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(2).Value = 1 Then
                Pedidos
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(3).Value = 1 Then
                Ecfs
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(4).Value = 1 Then
                Mips
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(5).Value = 1 Then
                Cartao
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(6).Value = 1 Then
                Inventario
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
        End If
    Next Emp
    '****************************************************************************************************************************
    If ImportacaoOk = False Then GoTo 1000
    '****************************************************************************************************************************
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
    '****************************************************************************************************************************
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    '****************************************************************************************************************************
    LibUnLock
    '****************************************************************************************************************************
    LblMsnEmp = ""
    LblMsn = "Importações de Lançamentos Fiscais-Superus"
    LblMens = ""
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Importação realizada com Sucesso !!!", vbInformation, "Atenção !!!"
    Me.Show: DoEvents
    '****************************************************************************************************************************
    GoTo 2000
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Importação Cancelada" + Chr(13) + "Ajuste o Problema e REFAÇA !!!", vbInformation, "Atenção !!!"
    Me.Show: DoEvents
    '****************************************************************************************************************************
2000
    FraCarga.Visible = True
    FraData.Visible = True
    '****************************************************************************************************************************
    FraCod.Enabled = True
    FraData.Enabled = True
    '****************************************************************************************************************************
    CmdExcluir.Enabled = True
    CmdOk.Enabled = True
    cmdLiberar.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************************************************************
    TxtChave = ""
    ListaChave.Clear
    '****************************************************************************************************************************
    If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
        CmdOk.Enabled = False
        CmdExcluir.Enabled = False
    Else
        CmdOk.SetFocus
    End If
    '****************************************************************************************************************************
    For A = 1 To 6: ChkTipo(A).Value = 0: Next A
    ChkLimpar.Value = 0
    ChkCadastral.Value = 0
    ChkDenuncia.Value = 0
    ChkRegistro.Value = 0
    TxtChave = ""
    ListaChave.Clear
    For A = 0 To ListaCadastral.ListCount - 1: ListaCadastral.Selected(A) = False: Next A
    For A = 0 To ListaEmpresa.ListCount - 1: ListaEmpresa.Selected(A) = False: Next A
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Visible = False
    '****************************************************************************************************************************
    XTermometro.Value = 0
    XTermometro.Visible = False
    '****************************************************************************************************************************
    LblMsnEmp = ""
    LblMsn = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ChkLimpar_Click()
    ChkCadastral.Value = 0
End Sub
Private Sub ChkCadastral_Click()
    If ChkCadastral.Value = 1 Then
        ChkCadastrais = True
        For A = 1 To 6
            ChkTipo(A).Value = 0
        Next A
        ChkLimpar.Value = 0
        FraEmpresa.Visible = False
        ChkTodos.Value = 0
        OpIncluirDenuncia.Value = False
        OpSomenteDenuncia.Value = False
        ListaCadastral.Visible = True
        LblDadosCadastrais.Visible = True
        ChkTodosCadastrais.Visible = True
        CmdCadastrais.Enabled = True
        CmdOk.Enabled = False
        CmdExcluir.Enabled = False
        FraRegistro.Visible = False
        ChkCadastral.Value = 1
        LblData.Visible = False
        LblDataA.Visible = False
        TxtDataIni.Visible = False
        TxtDataFin.Visible = False
    Else
        FraEmpresa.Visible = True
        ListaCadastral.Visible = False
        LblDadosCadastrais.Visible = False
        ChkTodosCadastrais.Visible = False
        For A = 0 To ListaCadastral.ListCount - 1
           ListaCadastral.Selected(A) = False
        Next A
        ListaCadastral.ListIndex = 0
        ListaCadastral.TopIndex = 0
        CmdCadastrais.Enabled = False
        CmdOk.Enabled = False
        CmdExcluir.Enabled = False
        LblData.Visible = True
        LblDataA.Visible = True
        TxtDataIni.Visible = True
        TxtDataFin.Visible = True
    End If
    ChkCadastrais = False
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    ListaCadastral.Visible = False
    LblDadosCadastrais.Visible = False
    ChkTodosCadastrais.Visible = False

    FraEmpresa.Visible = True
    For A = 0 To ListaCadastral.ListCount - 1
        ListaCadastral.Selected(A) = False
    Next A
    
    If Index = 1 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("E") + Chr(13)
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 2 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("S")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 3 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("S")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 4 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("M")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 6 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("M")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If ChkCadastrais = True Then Exit Sub
    ChkCadastral.Value = 0
    TestaChk
End Sub
Private Sub TestaChk()
    B = 0
    CmdOk.Enabled = False
    CmdExcluir.Enabled = False
    For A = 1 To 6
        If ChkTipo(A).Value = 1 Then
           B = B + 1
        End If
    Next A
    If B > 0 Then
       FraRegistro.Visible = True
       TxtChave = ""
       ListaChave.Clear
       CmdOk.Enabled = True
       CmdExcluir.Enabled = True
    End If
       
    If B <> 1 Or ChkTipo(5).Value = 1 Or ChkTipo(6).Value = 1 Then
        FraRegistro.Visible = False
        ChkLimpar.Visible = True
        ChkRegistro.Value = 0
        TxtChave = ""
        ListaChave.Clear
        FraRegistro.Height = 350
    End If
    
    If ChkRegistro.Value = Checked And ListaChave.ListCount = 0 Then
       CmdOk.Enabled = False
       CmdExcluir.Enabled = False
    End If

End Sub
Private Sub ChkRegistro_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 And ChkRegistro.Value = 1 Then
        Mensagem = "Selecione pelo menos uma empresa"
        Me.Hide
        Screen.MousePointer = 0
        MsgBox Mensagem, vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtChave = ""
        ListaChave.Clear
        ListaEmpresa.SetFocus
        ChkRegistro.Value = 0
        If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
            CmdOk.Enabled = False
            CmdExcluir.Enabled = False
        End If
        Exit Sub
    End If
    If ChkRegistro.Value = 1 Then
        FraRegistro.Height = 2180
        ChkLimpar.Value = 0
        ChkLimpar.Visible = False
        CmdExcluir.Enabled = False
        CmdOk.Enabled = False
        TxtChave.SetFocus
    Else
        FraRegistro.Height = 350
        ChkLimpar.Visible = True
        TxtChave = ""
        ListaChave.Clear
        CmdExcluir.Enabled = True
        CmdOk.Enabled = True
        If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
            CmdOk.Enabled = False
            CmdExcluir.Enabled = False
        End If
    End If
    TestaChk
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosCadastrais_Click()
    If ChkTodosCadastrais.Value = 1 Then
       For A = 0 To ListaCadastral.ListCount - 2
           ListaCadastral.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaCadastral.ListCount - 1
           ListaCadastral.Selected(A) = False
       Next A
    End If
    ListaCadastral.TopIndex = 0
    ListaCadastral.ListIndex = -1
End Sub

'********************************************************************************************************************************
Private Sub ListaCadastral_Click()
    If ListaCadastral.Selected(10) = True Then
        '************************************************************************************************************************
        Me.Hide
        MsgSair = MsgBox("Esta execução está sendo" + Chr(13) + "sob orientação da Linner ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgSair = vbNo Then
            Me.Show: DoEvents
            ListaCadastral.Selected(10) = False
            Exit Sub
        End If
        Me.Show: DoEvents
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
Private Sub TxtChave_GotFocus()
    '****************************************************************************************************************************
    TxtChave.SelStart = 0
    TxtChave.SelLength = Len(TxtChave)
End Sub
Private Sub TxtChave_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaChave.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtChave_LostFocus()
    If TxtChave <> "" Then
        '****************************************************************************************************************************
        Mensagem = ""
        '****************************************************************************************************************************
        If ChkTipo(1).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Gems para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Gems não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(2).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Pedido para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Pedido não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(3).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Ecf para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Ecf não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(4).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Mip para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Mip não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If Mensagem <> "" Then
           TxtChaveDisp
        Else
           ListaChave_ADD
        End If
    End If
End Sub
Private Sub TxtChaveDisp()
    DoEvents
    Me.Hide
    Screen.MousePointer = 0
    MsgBox Mensagem, vbExclamation, "Atenção !!!"
    Me.Show: DoEvents
End Sub
Private Sub ListaChave_ADD()
    If TxtChave = "" Then Exit Sub
    If Mensagem <> "" Then Exit Sub
    For A = 0 To ListaChave.ListCount - 1
        If ListaChave.List(A) = EmpresaTxtChave + "-" + TxtChave Then
           TxtChave = ""
           Exit Sub
        End If
    Next A
    ListaChave.AddItem (EmpresaTxtChave + "-" + TxtChave)
    If ListaChave.ListCount <> 0 Then
       CmdOk.Enabled = True
    Else
       CmdOk.Enabled = False
    End If
    If ListaChave.ListCount = 0 Then
       CmdOk.Enabled = False
    End If
    TxtChave = ""
    TxtChave.SetFocus
End Sub
Private Sub ListaChave_DblClick()
    ListaChave.RemoveItem (ListaChave.ListIndex)
    If ListaChave.ListCount <> 0 Then
       CmdOk.Enabled = True
    Else
       CmdOk.Enabled = False
    End If
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        If Format(TxtDataIni, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataIni = DataIni: TxtDataIni.SetFocus
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then CmdOk.SetFocus
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOk.SetFocus
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Format(TxtDataFin, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataFin = DataFin: TxtDataFin.SetFocus
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
           TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub CmdCadastrais_Click()
    If PLstCount(ListaCadastral) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma opção de importação dos dados cadastrais.", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        ListaCadastral.SetFocus
        Exit Sub
    End If
    Dim A_Tab As Integer
    Dim NumDias As Variant
    '****************************************************************************************************************************
    If BlqTest(True) = True Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    FraCarga.Visible = False
    FraData.Visible = False
    '****************************************************************************************************************************
    NumDias = 60
    '****************************************************************************************************************************
    CmdOk.Enabled = False
    CmdExcluir.Enabled = False
    FraCod.Enabled = False
    FraData.Enabled = False
    '****************************************************************************************************************************
    FraCarga.Visible = False
    CmdCadastrais.Enabled = False
    CmdOk.Enabled = False
    CmdExcluir.Enabled = False
    CmdCancel.Enabled = False
    cmdLiberar.Enabled = False
    CmdExcluir.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMens.Visible = True
    XTermometro.Visible = True
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 100
    '****************************************************************************************************************************
    XTermometro.Value = 15
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr("9999")
    Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
    If TblConsCfop.EOF Then
        SQL = "INSERT INTO LIVCFOP (CODIGO,CFOPST,NOME,SERVICO,CODBASECRED,CIAP) VALUES ('9999','9999','SEM MOVIMENTO FISCAL','','','')"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsCfop = Nothing
    '****************************************************************************************************************************
    If ListaCadastral.Selected(4) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " AJUSTANDO CADASTROS DE LIVECFs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT"
        SQL = SQL + " DISTINCT P.ModeloEquipamento AS Fabricante," + Chr(13)
        SQL = SQL + " P.ModeloEquipamento AS Modelo," + Chr(13)
        SQL = SQL + " '01/01/2000' AS Aquisicao," + Chr(13)
        SQL = SQL + " P.NumeroSerie AS Serial," + Chr(13)
        SQL = SQL + " P.Pdv AS Ecf," + Chr(13)
        SQL = SQL + " V.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " P.ModDocFiscal AS ModDocFiscal" + Chr(13)
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + "  P" + Chr(13)
        SQL = SQL + " INNER JOIN " + CaminhoSistemaTerceiros + ".Loja" + Link + "  L" + Chr(13)
        SQL = SQL + " ON P.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " INNER JOIN " + CaminhoSistemaTerceiros + ".Loja" + Link + "  LN" + Chr(13)
        SQL = SQL + " On LN.Codigo = CASE" + Chr(13)
        SQL = SQL + " WHEN NVL(L.LojaNota, 0) > 0 THEN" + Chr(13)
        SQL = SQL + " L.LojaNota" + Chr(13)
        SQL = SQL + " ELSE L.Codigo END" + Chr(13)
        SQL = SQL + " INNER JOIN VinculoEmpresa V" + Chr(13)
        SQL = SQL + " ON LN.NumeroLoja = V.Empresa" + Chr(13)
        SQL = SQL + " WHERE P.Status <>  'I'" + Chr(13)
        SQL = SQL + " ORDER BY V.Empresa,P.Pdv"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If (IsNull(TblCons("Serial"))) Then
                    MsgBox " Consta para o PDV " + CStr(TblCons("Ecf")) + " sem numero de serie. Verifique!", vbInformation, "Atenção !!!"
                    GoTo 167
                End If
                Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblCons("Empresa")), "####"), "Emp"), "##")
                SQL = " SELECT Ecf, Empresa, Serial, Fabricante, Aquisicao, Modelo" + Chr(13)
                SQL = SQL + " FROM  LivEcf" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(PFormat(Empresa, "##")) + Chr(13)
                SQL = SQL + " AND   Ecf = " + MSqlStr(PFormat(TblCons("Ecf"), "###"))
                Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
                If TblCons("ModDocFiscal") = "59" Then
                    Serial = Right(PFormat(MLeft(TblCons("Serial"), "-"), "{####################}"), 9)
                Else
                    Serial = TblCons("Serial")
                End If
                If Not (TblConsEcf.EOF) Then
                    SQL = " UPDATE LivEcf SET" + Chr(13)
                    SQL = SQL + " Tipo = " + MSqlStr(TblCons("ModDocFiscal")) + "," + Chr(13)
                    SQL = SQL + " Serial = " + MSqlStr(Serial) + "," + Chr(13)
                    SQL = SQL + " Fabricante = " + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + " Aquisicao = " + MsqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + " Modelo = " + MSqlStr(TblCons("Modelo")) + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(PFormat(TblCons("Empresa"), "##")) + Chr(13)
                    SQL = SQL + " AND   Ecf = " + MSqlStr(PFormat(TblCons("Ecf"), "###"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO LivEcf (Ecf, Empresa, Serial, Fabricante, Aquisicao, Modelo,Tipo) VALUES " + Chr(13)
                    SQL = SQL + "(" + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(TblCons("Ecf"), "###")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(Empresa, "##")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Serial) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + MsqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Modelo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("ModDocFiscal")) + Chr(13)
                    SQL = SQL + ")"
                    AbreTabela.SqlSELECT (SQL)
                End If
167
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    XTermometro.Value = XTermometro.Value + 2: DoEvents
    
    If ListaCadastral.Selected(1) = True Then
        AjustaCep
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 28: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(10) = True Then
            '************************************************************************************************************************
        LblMens.Caption = "AJUSTANDO FORNECEDORES-CODPESSOAS": DoEvents
        '************************************************************************************************************************
        SQL = "    UPDATE CODPESSOAS SET" + Chr(13)
        SQL = SQL + "            PESSOAS = 0" + Chr(13)
        SQL = SQL + "     WHERE  TIPO = 'FOR'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "     DROP TABLE " + UsuarioOracle + ".X_TMP" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "     CREATE TABLE " + UsuarioOracle + ".X_TMP AS" + Chr(13)
        SQL = SQL + "     SELECT *" + Chr(13)
        SQL = SQL + "     FROM (" + Chr(13)
        SQL = SQL + "           SELECT DISTINCT" + Chr(13)
        SQL = SQL + "                 V.CNPJCPF," + Chr(13)
        SQL = SQL + "                 V.CODIGO," + Chr(13)
        SQL = SQL + "                 V.REFERENCIA" + Chr(13)
        SQL = SQL + "           FROM (" + Chr(13)
        SQL = SQL + "                 SELECT CNPJCPF," + Chr(13)
        SQL = SQL + "                       MIN(CODIGO) AS CODIGO," + Chr(13)
        SQL = SQL + "                       MIN(REFERENCIA) As REFERENCIA" + Chr(13)
        SQL = SQL + "                 FROM (" + Chr(13)
        SQL = SQL + "                       SELECT F.CNPJCPF,F.CODIGO," + Chr(13)
        SQL = SQL + "                             V.REFERENCIA" + Chr(13)
        SQL = SQL + "                       FROM   CADFORNECEDOR F," + Chr(13)
        SQL = SQL + "                             " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  V" + Chr(13)
        SQL = SQL + "                       WHERE F.CnpjCpf = V.CnpjCpf" + Chr(13)
        SQL = SQL + "                       AND    F.CNPJCPF<>'00.000.000/0000-00'" + Chr(13)
        SQL = SQL + "                       AND    V.CNPJCPF<>'00.000.000/0000-00'" + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + "                 GROUP BY CNPJCPF" + Chr(13)
        SQL = SQL + "               ) V," + Chr(13)
        SQL = SQL + "               ESTGEMS G" + Chr(13)
        SQL = SQL + "           WHERE G.DOCUMENTOEMITENTE = V.Codigo" + Chr(13)
        SQL = SQL + "           )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "     UPDATE CODPESSOAS P SET" + Chr(13)
        SQL = SQL + "     P.PESSOAS = (SELECT X.REFERENCIA" + Chr(13)
        SQL = SQL + "                  FROM  " + UsuarioOracle + ".X_TMP X" + Chr(13)
        SQL = SQL + "                  WHERE X.Codigo = P.Codigo" + Chr(13)
        SQL = SQL + "                  AND   P.TIPO = 'FOR'" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + "     WHERE EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "                   FROM  " + UsuarioOracle + ".X_TMP X" + Chr(13)
        SQL = SQL + "                   WHERE X.Codigo = P.Codigo" + Chr(13)
        SQL = SQL + "                   AND   P.TIPO = 'FOR'" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "     UPDATE CADFORNECEDOR SET" + Chr(13)
        SQL = SQL + "     VINCULO = Codigo" + Chr(13)
        SQL = SQL + "     WHERE VINCULO <> CODIGO" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "     DELETE CADFORNECEDOR" + Chr(13)
        SQL = SQL + "     WHERE  CODIGO IN (SELECT CODIGO" + Chr(13)
        SQL = SQL + "                       From CODPESSOAS" + Chr(13)
        SQL = SQL + "                       WHERE PESSOAS = 0" + Chr(13)
        SQL = SQL + "                       AND   TIPO = 'FOR'" + Chr(13)
        SQL = SQL + "                      )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If ListaCadastral.Selected(5) = True Or ListaCadastral.Selected(6) = True Then
        '************************************************************************************************************************
        LblMens.Caption = "FORNECEDORES-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusFornecedor (NumDias)
        SuperusOperadora (NumDias)
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadFornecedor A SET" + Chr(13)
        SQL = SQL + " (A.Ativo," + Chr(13)
        SQL = SQL + "  A.Tipo," + Chr(13)
        SQL = SQL + "  A.TipoPagamento," + Chr(13)
        SQL = SQL + "  A.FisJur," + Chr(13)
        SQL = SQL + "  A.CnpjCpf," + Chr(13)
        SQL = SQL + "  A.IeRg," + Chr(13)
        SQL = SQL + "  A.Caepf," + Chr(13)
        SQL = SQL + "  A.Nome," + Chr(13)
        SQL = SQL + "  A.Razao," + Chr(13)
        SQL = SQL + "  A.Endereco," + Chr(13)
        SQL = SQL + "  A.Numero," + Chr(13)
        SQL = SQL + "  A.Bairro," + Chr(13)
        SQL = SQL + "  A.Cep," + Chr(13)
        SQL = SQL + "  A.CodMunicipio," + Chr(13)
        SQL = SQL + "  A.CodPais," + Chr(13)
        SQL = SQL + "  A.CreditoIcms," + Chr(13)
        SQL = SQL + "  A.CreditoIpi," + Chr(13)
        SQL = SQL + "  A.CreditoPis," + Chr(13)
        SQL = SQL + "  A.CreditoCoFins," + Chr(13)
        SQL = SQL + "  A.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  A.CreditoBasePis" + Chr(13)
        SQL = SQL + " )                = (SELECT " + Chr(13)
        SQL = SQL + "                     B.Ativo," + Chr(13)
        SQL = SQL + "                     B.Tipo," + Chr(13)
        SQL = SQL + "                     B.TipoPagamento," + Chr(13)
        SQL = SQL + "                     B.FisJur," + Chr(13)
        SQL = SQL + "                     B.CnpjCpf," + Chr(13)
        SQL = SQL + "                     B.IeRg," + Chr(13)
        SQL = SQL + "                     B.Caepf," + Chr(13)
        SQL = SQL + "                     SUBSTR(B.Nome,1,28)," + Chr(13)
        SQL = SQL + "                     B.Razao," + Chr(13)
        SQL = SQL + "                     B.Endereco," + Chr(13)
        SQL = SQL + "                     B.Numero," + Chr(13)
        SQL = SQL + "                     B.Bairro," + Chr(13)
        SQL = SQL + "                     NVL(B.Cep,'00000000')," + Chr(13)
        SQL = SQL + "                     B.CodMunicipio," + Chr(13)
        SQL = SQL + "                     B.CodPais," + Chr(13)
        SQL = SQL + "                     B.CreditoIcms," + Chr(13)
        SQL = SQL + "                     B.CreditoIpi," + Chr(13)
        SQL = SQL + "                     B.CreditoPis," + Chr(13)
        SQL = SQL + "                     B.CreditoCoFins," + Chr(13)
        SQL = SQL + "                     B.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "                     B.CreditoBasePis" + Chr(13)
        SQL = SQL + "                     FROM " + UsuarioOracle + ".SuperusFornecedorTmp B" + Chr(13)
        SQL = SQL + "                     WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusFornecedorTmp B " + Chr(13)
        SQL = SQL + "               WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "               )"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(6) = True Then
        LblMens.Caption = " OPERADORADAS DE CARTÃO-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadFornecedor A SET" + Chr(13)
        SQL = SQL + " (A.Codigo," + Chr(13)
        SQL = SQL + " A.Ativo," + Chr(13)
        SQL = SQL + " A.Tipo," + Chr(13)
        SQL = SQL + " A.TipoPagamento," + Chr(13)
        SQL = SQL + " A.FisJur," + Chr(13)
        SQL = SQL + " A.CnpjCpf," + Chr(13)
        SQL = SQL + " A.IeRg," + Chr(13)
        SQL = SQL + " A.Nome," + Chr(13)
        SQL = SQL + " A.Razao," + Chr(13)
        SQL = SQL + " A.Endereco," + Chr(13)
        SQL = SQL + " A.Numero," + Chr(13)
        SQL = SQL + " A.Bairro," + Chr(13)
        SQL = SQL + " A.Cep," + Chr(13)
        SQL = SQL + " A.CodMunicipio," + Chr(13)
        SQL = SQL + " A.CodPais," + Chr(13)
        SQL = SQL + " A.CreditoIcms," + Chr(13)
        SQL = SQL + " A.CreditoIpi," + Chr(13)
        SQL = SQL + " A.CreditoPis," + Chr(13)
        SQL = SQL + " A.CreditoCoFins," + Chr(13)
        SQL = SQL + " A.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + " A.CreditoBasePis)" + Chr(13)
        SQL = SQL + "                = (SELECT DISTINCT " + Chr(13)
        SQL = SQL + "  B.Codigo," + Chr(13)
        SQL = SQL + "  B.Ativo," + Chr(13)
        SQL = SQL + "  B.Tipo," + Chr(13)
        SQL = SQL + "  B.TipoPagamento," + Chr(13)
        SQL = SQL + "  B.FisJur," + Chr(13)
        SQL = SQL + "  B.CnpjCpf," + Chr(13)
        SQL = SQL + "  SUBSTR(TRIM(B.IeRg),1,18), " + Chr(13)
        SQL = SQL + "  SUBSTR(B.Nome,1,28)," + Chr(13)
        SQL = SQL + "  B.Razao," + Chr(13)
        SQL = SQL + "  B.Endereco," + Chr(13)
        SQL = SQL + "  B.Numero," + Chr(13)
        SQL = SQL + "  B.Bairro," + Chr(13)
        SQL = SQL + "  NVL(B.Cep,'00000000')," + Chr(13)
        SQL = SQL + "  B.CodMunicipio," + Chr(13)
        SQL = SQL + "  B.CodPais," + Chr(13)
        SQL = SQL + "  B.CreditoIcms," + Chr(13)
        SQL = SQL + "  B.CreditoIpi," + Chr(13)
        SQL = SQL + "  B.CreditoPis," + Chr(13)
        SQL = SQL + "  B.CreditoCoFins," + Chr(13)
        SQL = SQL + "  B.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  B.CreditoBasePis"
        SQL = SQL + "  FROM " + UsuarioOracle + ".SuperusOperadoraTmp B" + Chr(13)
        SQL = SQL + "                     WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusOperadoraTmp B " + Chr(13)
        SQL = SQL + "               WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "               )"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(5) = True Or ListaCadastral.Selected(6) = True Then
        '************************************************************************************************************************
        LblMens.Caption = "FORNECEDORES-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadFornecedor (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Ativo," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " TipoPagamento," + Chr(13)
        SQL = SQL + " FisJur," + Chr(13)
        SQL = SQL + " CnpjCpf," + Chr(13)
        SQL = SQL + " IeRg," + Chr(13)
        SQL = SQL + " Caepf," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " Razao," + Chr(13)
        SQL = SQL + " Endereco," + Chr(13)
        SQL = SQL + " Numero," + Chr(13)
        SQL = SQL + " Bairro," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CodMunicipio," + Chr(13)
        SQL = SQL + " CodPais," + Chr(13)
        SQL = SQL + " CreditoIcms," + Chr(13)
        SQL = SQL + " CreditoIpi," + Chr(13)
        SQL = SQL + " CreditoPis," + Chr(13)
        SQL = SQL + " CreditoCoFins," + Chr(13)
        SQL = SQL + " CreditoBaseCoFins," + Chr(13)
        SQL = SQL + " CreditoBasePis)" + Chr(13)
        SQL = SQL + " (SELECT "
        SQL = SQL + "  Codigo," + Chr(13)
        SQL = SQL + "  Ativo," + Chr(13)
        SQL = SQL + "  Tipo," + Chr(13)
        SQL = SQL + "  TipoPagamento," + Chr(13)
        SQL = SQL + "  FisJur," + Chr(13)
        SQL = SQL + "  CnpjCpf," + Chr(13)
        SQL = SQL + "  SUBSTR(TRIM(IeRg),1,18), " + Chr(13)
        SQL = SQL + "  Caepf," + Chr(13)
        SQL = SQL + "  SUBSTR(Nome,1,28)," + Chr(13)
        SQL = SQL + "  Razao," + Chr(13)
        SQL = SQL + "  Endereco," + Chr(13)
        SQL = SQL + "  Numero," + Chr(13)
        SQL = SQL + "  Bairro," + Chr(13)
        SQL = SQL + "  NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + "  CodMunicipio," + Chr(13)
        SQL = SQL + "  CodPais," + Chr(13)
        SQL = SQL + "  CreditoIcms," + Chr(13)
        SQL = SQL + "  CreditoIpi," + Chr(13)
        SQL = SQL + "  CreditoPis," + Chr(13)
        SQL = SQL + "  CreditoCoFins," + Chr(13)
        SQL = SQL + "  CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  CreditoBasePis"
        SQL = SQL + "  FROM " + UsuarioOracle + ".SuperusFornecedorTmp" + Chr(13)
        SQL = SQL + "  WHERE CODIGO IS NOT NULL" + Chr(13)
        SQL = SQL + "  AND Codigo NOT IN (SELECT Codigo FROM CadFornecedor)"
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + "  SELECT " + Chr(13)
        SQL = SQL + "  Codigo," + Chr(13)
        SQL = SQL + "  Ativo," + Chr(13)
        SQL = SQL + "  Tipo," + Chr(13)
        SQL = SQL + "  TipoPagamento," + Chr(13)
        SQL = SQL + "  FisJur," + Chr(13)
        SQL = SQL + "  CnpjCpf," + Chr(13)
        SQL = SQL + "  SUBSTR(TRIM(IeRg),1,18), " + Chr(13)
        SQL = SQL + "  Caepf," + Chr(13)
        SQL = SQL + "  SUBSTR(Nome,1,28)," + Chr(13)
        SQL = SQL + "  Razao," + Chr(13)
        SQL = SQL + "  Endereco," + Chr(13)
        SQL = SQL + "  Numero," + Chr(13)
        SQL = SQL + "  Bairro," + Chr(13)
        SQL = SQL + "  NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + "  CodMunicipio," + Chr(13)
        SQL = SQL + "  CodPais," + Chr(13)
        SQL = SQL + "  CreditoIcms," + Chr(13)
        SQL = SQL + "  CreditoIpi," + Chr(13)
        SQL = SQL + "  CreditoPis," + Chr(13)
        SQL = SQL + "  CreditoCoFins," + Chr(13)
        SQL = SQL + "  CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  CreditoBasePis"
        SQL = SQL + "  FROM CadFornecedor" + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 2: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(6) = True Then
        '************************************************************************************************************************
        LblMens.Caption = "OPERADORAS-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadFornecedor (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Ativo," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " TipoPagamento," + Chr(13)
        SQL = SQL + " FisJur," + Chr(13)
        SQL = SQL + " CnpjCpf," + Chr(13)
        SQL = SQL + " IeRg," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " Razao," + Chr(13)
        SQL = SQL + " Endereco," + Chr(13)
        SQL = SQL + " Numero," + Chr(13)
        SQL = SQL + " Bairro," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CodMunicipio," + Chr(13)
        SQL = SQL + " CodPais," + Chr(13)
        SQL = SQL + " CreditoIcms," + Chr(13)
        SQL = SQL + " CreditoIpi," + Chr(13)
        SQL = SQL + " CreditoPis," + Chr(13)
        SQL = SQL + " CreditoCoFins," + Chr(13)
        SQL = SQL + " CreditoBaseCoFins," + Chr(13)
        SQL = SQL + " CreditoBasePis)" + Chr(13)
        SQL = SQL + " (SELECT "
        SQL = SQL + "  Codigo," + Chr(13)
        SQL = SQL + "  Ativo," + Chr(13)
        SQL = SQL + "  Tipo," + Chr(13)
        SQL = SQL + "  TipoPagamento," + Chr(13)
        SQL = SQL + "  FisJur," + Chr(13)
        SQL = SQL + "  CnpjCpf," + Chr(13)
        SQL = SQL + "  SUBSTR(TRIM(IeRg),1,18), " + Chr(13)
        SQL = SQL + "  SUBSTR(Nome,1,28)," + Chr(13)
        SQL = SQL + "  Razao," + Chr(13)
        SQL = SQL + "  Endereco," + Chr(13)
        SQL = SQL + "  Numero," + Chr(13)
        SQL = SQL + "  Bairro," + Chr(13)
        SQL = SQL + "  NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + "  CodMunicipio," + Chr(13)
        SQL = SQL + "  CodPais," + Chr(13)
        SQL = SQL + "  CreditoIcms," + Chr(13)
        SQL = SQL + "  CreditoIpi," + Chr(13)
        SQL = SQL + "  CreditoPis," + Chr(13)
        SQL = SQL + "  CreditoCoFins," + Chr(13)
        SQL = SQL + "  CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  CreditoBasePis"
        SQL = SQL + "  FROM " + UsuarioOracle + ".SuperusOperadoraTmp" + Chr(13)
        SQL = SQL + "  WHERE CODIGO IS NOT NULL" + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + "  SELECT " + Chr(13)
        SQL = SQL + "  Codigo," + Chr(13)
        SQL = SQL + "  Ativo," + Chr(13)
        SQL = SQL + "  Tipo," + Chr(13)
        SQL = SQL + "  TipoPagamento," + Chr(13)
        SQL = SQL + "  FisJur," + Chr(13)
        SQL = SQL + "  CnpjCpf," + Chr(13)
        SQL = SQL + "  SUBSTR(TRIM(IeRg),1,18), " + Chr(13)
        SQL = SQL + "  Nome," + Chr(13)
        SQL = SQL + "  Razao," + Chr(13)
        SQL = SQL + "  Endereco," + Chr(13)
        SQL = SQL + "  Numero," + Chr(13)
        SQL = SQL + "  Bairro," + Chr(13)
        SQL = SQL + "  NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + "  CodMunicipio," + Chr(13)
        SQL = SQL + "  CodPais," + Chr(13)
        SQL = SQL + "  CreditoIcms," + Chr(13)
        SQL = SQL + "  CreditoIpi," + Chr(13)
        SQL = SQL + "  CreditoPis," + Chr(13)
        SQL = SQL + "  CreditoCoFins," + Chr(13)
        SQL = SQL + "  CreditoBaseCoFins," + Chr(13)
        SQL = SQL + "  CreditoBasePis"
        SQL = SQL + "  FROM CadFornecedor" + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
    End If
    If ListaCadastral.Selected(5) = True Or ListaCadastral.Selected(6) = True Then
        SQL = " SELECT Referencia,Vinculo" + Chr(13)
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_Pessoas" + Link + Chr(13)
        SQL = SQL + " WHERE Vinculo <> 0" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
                SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
                SQL = SQL + " AND   Pessoas = " + MSqlStr(TblCons("Referencia"))
                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                Codigo = TblConsVinc("Codigo")
                Set TblConsVinc = Nothing
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
                SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
                SQL = SQL + " AND   Pessoas = " + MSqlStr(TblCons("Vinculo"))
                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                Vinculo = TblConsVinc("Codigo")
                Set TblConsVinc = Nothing
                '****************************************************************************************************************
                LblMens.Caption = " FORNECEDORES-VINCULO:" + Vinculo: DoEvents
                '****************************************************************************************************************
                SQL = " UPDATE CadFornecedor SET" + Chr(13)
                SQL = SQL + " Vinculo = " + MSqlStr(Vinculo) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(0) = True Or ListaCadastral.Selected(6) = True Then
        SuperusOperadora (NumDias)
        '****************************************************************************************************************************
        SQL = " DELETE " + CaminhoOracle + ".CCCOperadora" + Chr(13)
        SQL = SQL + " WHERE Referencia IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + CaminhoOracle + ".CCCOperadora (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " Status," + Chr(13)
        SQL = SQL + " Banco," + Chr(13)
        SQL = SQL + " Empresas," + Chr(13)
        SQL = SQL + " Fornecedor," + Chr(13)
        SQL = SQL + " Referencia," + Chr(13)
        SQL = SQL + " DC)" + Chr(13)
        SQL = SQL + " (SELECT DISTINCT " + Chr(13)
        SQL = SQL + " REFERENCIA," + Chr(13)
        SQL = SQL + " SUBSTR(TRIM(Nome),1,20), " + Chr(13)
        SQL = SQL + MSqlStr("00") + "," + Chr(13)
        SQL = SQL + MSqlStr("000") + "," + Chr(13)
        SQL = SQL + MSqlStr("X") + "," + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Referencia" + "," + Chr(13)
        SQL = SQL + " DC" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".SuperusOperadoraTmp" + Chr(13)
        SQL = SQL + " WHERE Referencia NOT IN (SELECT NVL(Referencia,0) FROM CccOperadora)" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + CaminhoOracle + ".CCCOperadora O SET" + Chr(13)
        SQL = SQL + " (O.CODIGO) = (SELECT DISTINCT  S.REFERENCIA FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "               WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "               AND   S.Referencia IS NOT NULL" + Chr(13)
        SQL = SQL + "              )"
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "                WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "                AND   S.Referencia IS NOT NULL" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + CaminhoOracle + ".CCCOperadora O SET" + Chr(13)
        SQL = SQL + " (O.REFERENCIA,O.DC) = (SELECT DISTINCT  S.REFERENCIA,S.DC FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "                        WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "                        AND  (S.Referencia IS NOT NULL" + Chr(13)
        SQL = SQL + "                              OR" + Chr(13)
        SQL = SQL + "                              S.DC IS NOT NULL" + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        SQL = SQL + "                       )"
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "                        WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "                        AND  (S.Referencia IS NOT NULL" + Chr(13)
        SQL = SQL + "                              OR" + Chr(13)
        SQL = SQL + "                              S.DC IS NOT NULL" + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        SQL = SQL + "                       )"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + CaminhoOracle + ".CCCOperadora O SET" + Chr(13)
        SQL = SQL + " O.Nome = (SELECT  SUBSTR(TRIM(S.Nome),1,20) FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "           WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "           AND   SUBSTR(TRIM(S.Nome),1,20) IS NOT NULL" + Chr(13)
        SQL = SQL + "          )"
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusOperadoraTmp S" + Chr(13)
        SQL = SQL + "           WHERE O.Referencia = S.Referencia" + Chr(13)
        SQL = SQL + "           AND   SUBSTR(TRIM(S.Nome),1,20) IS NOT NULL" + Chr(13)
        SQL = SQL + "          )"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(5) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-EXCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".TMP"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-CRIANDO TABELA": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + UsuarioOracle + ".TMP (CEP VARCHAR(8))"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-CRIANDO INDICES CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE INDEX I" + UsuarioOracle + ".X_TMP ON " + UsuarioOracle + ".TMP (CEP) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-ANALISANDO NOVOS CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CADFORNECEDOR SET CEP = '00000000' WHERE TRIM(CEP) IS NULL"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT '99'||REPLACE(F.CODIGO,'-','') AS Codigo,P.CIDADE AS Nome,P.Endereco AS Endereco,P.Bairro AS Bairro,P.Uf AS UF" + Chr(13)
        SQL = SQL + " FROM CADFORNECEDOR F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + " WHERE F.CEP = '00000000'" + Chr(13)
        SQL = SQL + " AND   REPLACE(F.CODIGO,'-','') = P.CODIGO" + Chr(13)
        SQL = SQL + " AND   '99'||REPLACE(F.CODIGO,'-','') IN (" + Chr(13)
        SQL = SQL + "                                           SELECT CEP FROM (" + Chr(13)
        SQL = SQL + "                                                             SELECT '99'||REPLACE(F.CODIGO,'-','') AS CEP" + Chr(13)
        SQL = SQL + "                                                             FROM CADFORNECEDOR F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + "                                                             WHERE F.CEP = '00000000'" + Chr(13)
        SQL = SQL + "                                                             AND   REPLACE(F.CODIGO,'-','') = P.CODIGO" + Chr(13)
        SQL = SQL + "                                                             MINUS" + Chr(13)
        SQL = SQL + "                                                             SELECT CODIGO FROM CEP" + Chr(13)
        SQL = SQL + "                                                            )" + Chr(13)
        SQL = SQL + "                                          )"
        SQL = SQL + " ORDER BY F.CODIGO"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT Codigo FROM CEP WHERE Codigo = " + MSqlStr(TblCons("Codigo"))
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                LblMens.Caption = " FORNECEDORES-NOVOS CEPs:" + TblCons("Codigo"): DoEvents
                '****************************************************************************************************************
                If TblConsCep.EOF Then
                    SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais) VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Codigo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Nome")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Endereco")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Bairro")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("UF")) + "," + Chr(13)
                    SQL = SQL + MSqlStr("1058") + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE CadFornecedor SET CEP = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(PFormat(Mid(TblCons("Codigo"), 3), "#####-#")): AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".TMP" + Chr(13)
        SQL = SQL + " SELECT CEP FROM CADFORNECEDOR" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT CODIGO FROM CEP"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-INCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Cep FROM " + UsuarioOracle + ".TMP"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                CepPadrao = TblCons("Cep"): VerCepPadrao
                '****************************************************************************************************************
                LblMens.Caption = "CEP : " + CepPadrao + " FORNECEDORES ...": DoEvents
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM CEP WHERE Codigo = " + MSqlStr(CepPadrao)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                If TblConsCep.EOF Then
                    SQL = " SELECT UF FROM CEP WHERE SUBSTR(Codigo,1,2) = " + MSqlStr(Mid(CepPadrao, 1, 2))
                    Set TblConsCepUF = AbreTabela.SqlSELECT(SQL)
                    If TblConsCepUF.EOF Then
                        UF = EmpresaUF
                    Else
                        UF = TblConsCepUF("UF")
                    End If
                    Set TblConsCepUF = Nothing
                    SQL = "INSERT INTO CEP (Codigo,Nome,UF,Pais) VALUES (" + MSqlStr(CepPadrao) + ",'NÃO CADASTRADO','" + UF + "','1058" + "')"
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadFornecedor SET Ativo = 'X' WHERE Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET TipoPagamento = '00' WHERE TipoPagamento IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET FisJur = 'J' WHERE FisJur IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CnpjCpf = '00.000.000/0000-00' WHERE CnpjCpf IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET IeRg = 'ISENTO' WHERE IeRg IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Nome = 'SEM NOME' WHERE Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Razao = 'SEM NOME' WHERE Razao IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Endereco = 'SEM ENDEREÇO'  WHERE Endereco IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Numero = 'S/N' WHERE Numero IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Bairro = 'CENTRO' WHERE Bairro IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Cep = '0000000' WHERE Cep IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoIcms = '100' WHERE CreditoIcms IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoIpi = '100' WHERE CreditoIpi IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoPis = '100' WHERE CreditoPis IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoCoFins = '100' WHERE CreditoCoFins IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoBaseCoFins = '100' WHERE CreditoBaseCoFins IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoBasePis = '100' WHERE CreditoBasePis IS NULL": AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(9) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusProdutoGrupo
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoGrupo (Codigo,Nome)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(GRUPO,'00000')) AS Grupo," + Chr(13)
        SQL = SQL + " Nome" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".SuperusProdutoGrupoTmp " + Chr(13)
        SQL = SQL + " WHERE TRIM(TO_CHAR(GRUPO,'00000')) <> '00000'" + Chr(13)
        SQL = SQL + " AND Not Exists (Select 1 FROM CadProdutoGrupo WHERE TRIM(TO_CHAR(SuperusProdutoGrupoTmp.GRUPO,'00000'))= CadProdutoGrupo.Codigo"
        SQL = SQL + " AND Codigo <> '00000')"
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE CadProdutoGrupo Set CadProdutoGrupo.Nome=" + Chr(13)
        SQL = SQL + " (SELECT Nome FROM  " + UsuarioOracle + ".SuperusProdutoGrupoTmp" + Chr(13)
        SQL = SQL + " WHERE TRIM(TO_CHAR(SuperusProdutoGrupoTmp.GRUPO,'00000'))= CadProdutoGrupo.Codigo" + Chr(13)
        SQL = SQL + " AND TRIM(TO_CHAR(SuperusProdutoGrupoTmp.GRUPO,'00000'))<>'00000')" + Chr(13)
        SQL = SQL + " WHERE CadProdutoGrupo.Codigo <> '00000'" + Chr(13)
        SQL = SQL + " AND CadProdutoGrupo.Nome <> (SELECT Nome FROM  " + UsuarioOracle + ".SuperusProdutoGrupoTmp" + Chr(13)
        SQL = SQL + " WHERE TRIM(TO_CHAR(SuperusProdutoGrupoTmp.GRUPO,'00000'))= CadProdutoGrupo.Codigo"
        SQL = SQL + " AND TRIM(TO_CHAR(SuperusProdutoGrupoTmp.GRUPO,'00000'))<>'00000')"
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DROP TABLE " + UsuarioOracle + ".CadProdutoUnidadeTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoUnidadeTmp AS" + Chr(13)
        SQL = SQL + " SELECT Unidade AS Codigo,MAX(UnidadeNome) AS Nome" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
        SQL = SQL + " GROUP BY Unidade"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE INDEX IX_CadProdutoUnidadeTmp_1 ON " + UsuarioOracle + ".CadProdutoUnidadeTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoUnidade (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Nome)" + Chr(13)
        SQL = SQL + " SELECT Codigo,Nome" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".CadProdutoUnidadeTmp" + Chr(13)
        SQL = SQL + " WHERE Codigo IN (" + Chr(13)
        SQL = SQL + "                  SELECT Codigo" + Chr(13)
        SQL = SQL + "                  FROM " + UsuarioOracle + ".CadProdutoUnidadeTmp" + Chr(13)
        SQL = SQL + "                  MINUS" + Chr(13)
        SQL = SQL + "                  SELECT Codigo" + Chr(13)
        SQL = SQL + "                  FROM CadProdutoUnidade" + Chr(13)
        SQL = SQL + "                 )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE CadProdutoUnidade U SET" + Chr(13)
        SQL = SQL + " U.Nome = (SELECT P.Nome FROM " + UsuarioOracle + ".CadProdutoUnidadeTmp" + " P" + Chr(13)
        SQL = SQL + "           WHERE P.Codigo = U.Codigo" + Chr(13)
        SQL = SQL + "           AND   P.Nome <> U.Nome" + Chr(13)
        SQL = SQL + "          )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".CadProdutoUnidadeTmp" + " P" + Chr(13)
        SQL = SQL + "               WHERE P.Codigo = U.Codigo" + Chr(13)
        SQL = SQL + "               AND   P.Nome <> U.Nome" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SuperusProdutoSetor
        '************************************************************************************************************************
        SQL = " SELECT * FROM " + UsuarioOracle + ".SuperusProdutoSetorTmp " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not TblCons.EOF Then
            TblCons.MoveFirst
            While Not TblCons.EOF
                SQL = "SELECT * FROM CadProdutoSetor" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Setor")) + Chr(13)
                Set TblConsVer = AbreTabela.SqlSELECT(SQL)
                If TblConsVer.EOF Then
                    '************************************************************************************************************
                    SQL = "INSERT INTO CadProdutoSetor (Codigo, Nome) VALUES (" + MSqlStr(TblCons("Setor")) + ", " + MSqlStr(TblCons("Nome")) + ") " + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    '************************************************************************************************************
                    SQL = "UPDATE CadProdutoSetor set Nome = " + MSqlStr(TblCons("Nome")) + " WHERE Codigo = " + TblCons("Setor") + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                TblCons.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Call Produtos
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoNatRec " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoNatRec" + Chr(13)
        SQL = SQL + "   (Empresa," + Chr(13)
        SQL = SQL + "    Codigo," + Chr(13)
        SQL = SQL + "    Produto," + Chr(13)
        SQL = SQL + "    Inicio," + Chr(13)
        SQL = SQL + "    Final," + Chr(13)
        SQL = SQL + "    RegimeApuracao," + Chr(13)
        SQL = SQL + "    CodTipoProduto " + Chr(13)
        SQL = SQL + "   )" + Chr(13)
        SQL = SQL + "    SELECT E.Codigo AS Empresa," + Chr(13)
        SQL = SQL + "           V.Codigo," + Chr(13)
        SQL = SQL + "           P.Codigo AS Produto," + Chr(13)
        SQL = SQL + "           V.Inicio," + Chr(13)
        SQL = SQL + "           V.Final," + Chr(13)
        SQL = SQL + "           V.RegimeApuracao," + Chr(13)
        SQL = SQL + "           V.TipoProduto" + Chr(13)
        SQL = SQL + "    FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ProdutosNatRec" + Link + " V," + Chr(13)
        SQL = SQL + "           VinculoEmpresa E," + Chr(13)
        SQL = SQL + "           CadProduto P" + Chr(13)
        SQL = SQL + "    WHERE V.Empresa = TO_NUMBER(E.Empresa)" + Chr(13)
        SQL = SQL + "    AND   V.Produto = P.Referencia" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoAliqPisCofins " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoAliqPisCofins (" + Chr(13)
        SQL = SQL + "  Produto," + Chr(13)
        SQL = SQL + "  Inicio," + Chr(13)
        SQL = SQL + "  Final," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  RegimeApuracao," + Chr(13)
        SQL = SQL + "  AliqCreditoPis," + Chr(13)
        SQL = SQL + "  AliqCreditoCofins,"
        SQL = SQL + "  CodTipoProduto)" + Chr(13)
        SQL = SQL + " SELECT P.Codigo, " + Chr(13)
        SQL = SQL + "        V.Inicio, " + Chr(13)
        SQL = SQL + "        V.Final, " + Chr(13)
        SQL = SQL + "        E.Codigo AS Empresa, " + Chr(13)
        SQL = SQL + "        V.RegimeApuracao, " + Chr(13)
        SQL = SQL + "        V.AliqCreditoPis, " + Chr(13)
        SQL = SQL + "        V.AliqCreditoCofins, " + Chr(13)
        SQL = SQL + "        V.TipoProduto" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqPisCofins" + Link + " V," + Chr(13)
        SQL = SQL + "       CadProduto P," + Chr(13)
        SQL = SQL + "       VinculoEmpresa E" + Chr(13)
        SQL = SQL + " WHERE V.Produto = P.Referencia " + Chr(13)
        SQL = SQL + " AND   LPAD(E.Empresa,4,'0') = LPAD(V.Empresa,4,'0')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoAliqIcms " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoAliqIcms " + Chr(13)
        SQL = SQL + " SELECT P.Codigo, " + Chr(13)
        SQL = SQL + " V.Inicio, " + Chr(13)
        SQL = SQL + " V.AliqIcms " + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.Produto = P.Referencia " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS-SUBST.TRIBUTÁRIA": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET" + Chr(13)
        SQL = SQL + " Situacao = '060'," + Chr(13)
        SQL = SQL + " SituacaoFE = '060'" + Chr(13)
        SQL = SQL + " WHERE Situacao NOT IN('010','030','060','070','370','110','130','170','210','230','260','270')" + Chr(13)
        SQL = SQL + " AND   Departamento = 'F'"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoEspecie": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoEspecie (Codigo,Nome) VALUES('0','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Especie = '0' WHERE Especie <> '0'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoEspecie WHERE Codigo <> '0'": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoClasse": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoClasse (Codigo,Nome) VALUES('00000', 'NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Classe = '00000' WHERE Classe <> '00000'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoClasse WHERE Codigo <> '00000'": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoGrupo WHERE Codigo = '00000'": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoGrupo (Codigo,Nome) VALUES('00000', 'NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoSetor": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoSetor (Codigo,Nome) VALUES('00', 'NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Setor = '00' WHERE Setor Is Null": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoEspecificacao": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoEspecificacao (Codigo,Nome) VALUES('000', 'NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Especificacao = '000' WHERE Especificacao <> '000'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoEspecificacao WHERE Codigo <> '000'": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadProdutoReferencia": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoReferencia (Codigo,Nome) VALUES('0', 'NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET Ativo = 'X' WHERE Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET CompraFator = 1 WHERE NVL(CompraFator,0) <> 1": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET ConversorFator = 1 WHERE NVL(ConversorFator,0) <> 1": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Especie = '0' WHERE Especie IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Classe = '00000'  WHERE Classe IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET NomeComplementar = Nome  WHERE NomeComplementar IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Nome = SUBSTR(NomeComplementar,1,40) WHERE Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Especificacao = '000' WHERE Especificacao IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Referencia = REPLACE(Codigo,'-','') WHERE Referencia = '00000-0000-0000'": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Referencia = REPLACE(Codigo,'-','') WHERE Referencia IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Ean = '00000000000' WHERE Ean IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Ean13 = '00000000000' WHERE Ean13 IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Dum14 = '000000000000' WHERE Dum14 IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET NatRec = '101' WHERE NatRec IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Vinculo = Codigo WHERE NVL(Vinculo,'000000') <> Codigo ": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DEPARTAMENTO-ANALISANDO": DoEvents
        '************************************************************************************************************************
GoTo ForaDpto:
        SuperusProdutoDepartamento
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DEPARTAMENTO-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProdutoDepartamento A SET" + Chr(13)
        SQL = SQL + "(A.Descricao," + Chr(13)
        SQL = SQL + " A.BasedeCalculo," + Chr(13)
        SQL = SQL + " A.Aliquota," + Chr(13)
        SQL = SQL + " A.Isentas," + Chr(13)
        SQL = SQL + " A.Outras," + Chr(13)
        SQL = SQL + " A.Totalizador," + Chr(13)
        SQL = SQL + " A.Tributacao" + Chr(13)
        SQL = SQL + ")                = (SELECT " + Chr(13)
        SQL = SQL + "                    B.Descricao," + Chr(13)
        SQL = SQL + "                    B.BasedeCalculo," + Chr(13)
        SQL = SQL + "                    B.Aliquota," + Chr(13)
        SQL = SQL + "                    B.Isentas," + Chr(13)
        SQL = SQL + "                    B.Outras," + Chr(13)
        SQL = SQL + "                    B.Totalizador," + Chr(13)
        SQL = SQL + "                    B.Tributacao" + Chr(13)
        SQL = SQL + "                    FROM " + UsuarioOracle + ".SuperusProdutoDepartamentoTmp B" + Chr(13)
        SQL = SQL + "                    WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusProdutoDepartamentoTmp B " + Chr(13)
        SQL = SQL + "               WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DEPARTAMENTO-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoDepartamento (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " BasedeCalculo," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " Isentas," + Chr(13)
        SQL = SQL + " Outras," + Chr(13)
        SQL = SQL + " Totalizador," + Chr(13)
        SQL = SQL + " Tributacao)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " BasedeCalculo," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " Isentas," + Chr(13)
        SQL = SQL + " Outras," + Chr(13)
        SQL = SQL + " Totalizador," + Chr(13)
        SQL = SQL + " Tributacao" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".SuperusProdutoDepartamentoTmp" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Descricao," + Chr(13)
        SQL = SQL + " BasedeCalculo," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " Isentas," + Chr(13)
        SQL = SQL + " Outras," + Chr(13)
        SQL = SQL + " Totalizador," + Chr(13)
        SQL = SQL + " Tributacao" + Chr(13)
        SQL = SQL + " FROM CadProdutoDepartamento" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DEPARTAMENTO-HISTÓRICO": DoEvents
        '************************************************************************************************************************
        SQL = " DELETE CadProdutoDeptoHis"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoDeptoHis (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Inicio)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " NVL(Departamento,'00') AS Departamento," + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + MsqlDat(Format("01/01/2009", "DD/MM/YYYY")) + Chr(13)
        SQL = SQL + " FROM CadProduto" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Inicio" + Chr(13)
        SQL = SQL + " FROM CadProdutoDeptoHis" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
ForaDpto:
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET Vinculo = Codigo WHERE  NVL(Vinculo,'00000') <> Codigo": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(8) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " TRIBUTAÇÃO PIS E COFINS": DoEvents
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsForpro"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO LivPisCofinsForPro (" + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Fornecedor," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Inicio," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CoFinS)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Trim(To_Char(L.NumeroLoja,'00'))," + Chr(13)
        SQL = SQL + " REPLACE(Trim(To_Char(F.Codigo_Forn/10,'00000.0')),'.','-')," + Chr(13)
        SQL = SQL + " REPLACE(Trim(To_Char(F.Codigo_Prod/10,'00000.0')),'.','-')," + Chr(13)
        SQL = SQL + " F.Inicio," + Chr(13)
        SQL = SQL + " F.Pis," + Chr(13)
        SQL = SQL + " F.Cofins" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".Fornecedor_PisCofins" + Link + " F," + CaminhoSistemaTerceiros + ".Loja" + Link + "  L" + "," + "CadEmpresa C" + Chr(13)
        SQL = SQL + " WHERE F.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   L.NumeroLoja = C.Codigo" + Chr(13)
        SQL = SQL + " AND   L.LojaVendas = 'S'" + Chr(13)
        SQL = SQL + " AND   REPLACE(Trim(To_Char(F.Codigo_Forn/10,'00000.0')),'.','-') IN (SELECT Codigo FROM CadFornecedor)" + Chr(13)
        SQL = SQL + " AND   REPLACE(Trim(To_Char(F.Codigo_Prod/10,'00000.0')),'.','-') IN (SELECT Codigo FROM CadProduto)" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " L.NumeroLoja," + Chr(13)
        SQL = SQL + " F.Codigo_Forn, " + Chr(13)
        SQL = SQL + " F.Codigo_Prod," + Chr(13)
        SQL = SQL + " F.Inicio," + Chr(13)
        SQL = SQL + " F.Pis," + Chr(13)
        SQL = SQL + " F.Cofins"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 10: DoEvents
    '****************************************************************************************************************************
    If ListaCadastral.Selected(3) = True Then
        LblMens.Caption = " DESTINATARIOS-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusDestinatario (NumDias)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadDestinatario A SET" + Chr(13)
        SQL = SQL + "(" + Chr(13)
        SQL = SQL + " A.Tipo," + Chr(13)
        SQL = SQL + " A.FisJur," + Chr(13)
        SQL = SQL + " A.CnpjCpf," + Chr(13)
        SQL = SQL + " A.IeRg," + Chr(13)
        SQL = SQL + " A.Nome," + Chr(13)
        SQL = SQL + " A.NomeFat," + Chr(13)
        SQL = SQL + " A.Endereco," + Chr(13)
        SQL = SQL + " A.Numero," + Chr(13)
        SQL = SQL + " A.Bairro," + Chr(13)
        SQL = SQL + " A.Cep," + Chr(13)
        SQL = SQL + " A.CodMunicipio," + Chr(13)
        SQL = SQL + " A.CodPais," + Chr(13)
        SQL = SQL + " A.Local" + Chr(13)
        SQL = SQL + ")                = (SELECT " + Chr(13)
        SQL = SQL + "                    B.Tipo," + Chr(13)
        SQL = SQL + "                    B.FisJur," + Chr(13)
        SQL = SQL + "                    B.CnpjCpf," + Chr(13)
        SQL = SQL + "                    B.IeRg," + Chr(13)
        SQL = SQL + "                    SUBSTR(B.Nome,1,28)," + Chr(13)
        SQL = SQL + "                    B.NomeFat," + Chr(13)
        SQL = SQL + "                    B.Endereco," + Chr(13)
        SQL = SQL + "                    B.Numero," + Chr(13)
        SQL = SQL + "                    B.Bairro," + Chr(13)
        SQL = SQL + "                    NVL(B.Cep,'00000000')," + Chr(13)
        SQL = SQL + "                    B.CodMunicipio," + Chr(13)
        SQL = SQL + "                    B.CodPais," + Chr(13)
        SQL = SQL + "                    B.Local" + Chr(13)
        SQL = SQL + "                    FROM " + UsuarioOracle + ".SuperusDestinatarioTmp B" + Chr(13)
        SQL = SQL + "                    WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusDestinatarioTmp B " + Chr(13)
        SQL = SQL + "               WHERE A.Codigo = B.Codigo" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadDestinatario (" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " FisJur," + Chr(13)
        SQL = SQL + " CnpjCpf," + Chr(13)
        SQL = SQL + " IeRg," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " NomeFat," + Chr(13)
        SQL = SQL + " Endereco," + Chr(13)
        SQL = SQL + " Numero," + Chr(13)
        SQL = SQL + " Bairro," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CodMunicipio," + Chr(13)
        SQL = SQL + " CodPais," + Chr(13)
        SQL = SQL + " Local)" + Chr(13)
        SQL = SQL + " SELECT "
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " FisJur," + Chr(13)
        SQL = SQL + " CnpjCpf," + Chr(13)
        SQL = SQL + " IeRg," + Chr(13)
        SQL = SQL + " SUBSTR(Nome,1,28)," + Chr(13)
        SQL = SQL + " NomeFat," + Chr(13)
        SQL = SQL + " Endereco," + Chr(13)
        SQL = SQL + " Numero," + Chr(13)
        SQL = SQL + " Bairro," + Chr(13)
        SQL = SQL + " NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + " CodMunicipio," + Chr(13)
        SQL = SQL + " CodPais," + Chr(13)
        SQL = SQL + " Local" + Chr(13)
        SQL = SQL + " FROM " + UsuarioOracle + ".SuperusDestinatarioTmp" + Chr(13)
        SQL = SQL + " WHERE CODIGO IS NOT NULL" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " FisJur," + Chr(13)
        SQL = SQL + " CnpjCpf," + Chr(13)
        SQL = SQL + " IeRg," + Chr(13)
        SQL = SQL + " SUBSTR(Nome,1,28)," + Chr(13)
        SQL = SQL + " NomeFat," + Chr(13)
        SQL = SQL + " Endereco," + Chr(13)
        SQL = SQL + " Numero," + Chr(13)
        SQL = SQL + " Bairro," + Chr(13)
        SQL = SQL + " NVL(Cep,'00000000')," + Chr(13)
        SQL = SQL + " CodMunicipio," + Chr(13)
        SQL = SQL + " CodPais," + Chr(13)
        SQL = SQL + " Local" + Chr(13)
        SQL = SQL + " FROM CadDestinatario" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-EXCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".TMP"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-CRIANDO TABELA": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + UsuarioOracle + ".TMP (CEP VARCHAR(8))"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-CRIANDO INDICES CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE INDEX I" + UsuarioOracle + ".X_TMP ON " + UsuarioOracle + ".TMP (CEP) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-ANALISANDO NOVOS CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadDestinatario SET CEP = '00000000' WHERE TRIM(CEP) IS NULL"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " SELECT '99'||REPLACE(F.CODIGO,'-','') AS Codigo,P.CIDADE AS Nome,P.Endereco AS Endereco,P.Bairro AS Bairro,P.Uf AS UF" + Chr(13)
        SQL = SQL + " FROM CADDestinatario F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + " WHERE F.CEP = '00000000'" + Chr(13)
        SQL = SQL + " AND   REPLACE(F.CODIGO,'-','') = P.CODIGO" + Chr(13)
        SQL = SQL + " AND   '99'||REPLACE(F.CODIGO,'-','') IN (" + Chr(13)
        SQL = SQL + "                                           SELECT CEP FROM (" + Chr(13)
        SQL = SQL + "                                                             SELECT '99'||REPLACE(F.CODIGO,'-','') AS CEP" + Chr(13)
        SQL = SQL + "                                                             FROM CADDESTINATARIO F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + "                                                             WHERE F.CEP = '00000000'" + Chr(13)
        SQL = SQL + "                                                             AND   REPLACE(F.CODIGO,'-','') = P.CODIGO" + Chr(13)
        SQL = SQL + "                                                             MINUS" + Chr(13)
        SQL = SQL + "                                                             SELECT CODIGO FROM CEP" + Chr(13)
        SQL = SQL + "                                                            )" + Chr(13)
        SQL = SQL + "                                          )"
        SQL = SQL + " ORDER BY F.CODIGO"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM CEP WHERE Codigo = " + MSqlStr(TblCons("Codigo"))
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                LblMens.Caption = " DESTINATARIOS-NOVOS CEPs:" + TblCons("Codigo"): DoEvents
                '****************************************************************************************************************
                If TblConsCep.EOF Then
                    SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais) VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Codigo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Nome")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Endereco")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Bairro")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("UF")) + "," + Chr(13)
                    SQL = SQL + MSqlStr("1058") + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE CADDestinatario SET CEP = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(PFormat(Mid(TblCons("Codigo"), 3), "#####-#")): AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".TMP" + Chr(13)
        SQL = SQL + " SELECT CEP FROM CadDestinatario" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT CODIGO FROM CEP"
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-INCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT * FROM " + UsuarioOracle + ".TMP"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                CepPadrao = TblCons("Cep"): VerCepPadrao
                '****************************************************************************************************************
                LblMens.Caption = "CEP : " + CepPadrao + " DESTINATARIOS ...": DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM CEP WHERE Codigo = " + MSqlStr(CepPadrao)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                If TblConsCep.EOF Then
                    SQL = " SELECT UF FROM CEP WHERE SUBSTR(Codigo,1,2) = " + MSqlStr(Mid(CepPadrao, 1, 2))
                    Set TblConsCepUF = AbreTabela.SqlSELECT(SQL)
                    If TblConsCepUF.EOF Then
                        UF = EmpresaUF
                    Else
                        UF = TblConsCepUF("UF")
                    End If
                    Set TblConsCepUF = Nothing
                    SQL = "INSERT INTO CEP (Codigo,Nome,UF,Pais) VALUES (" + MSqlStr(CepPadrao) + ",'NÃO CADASTRADO','" + UF + "','1058" + "')"
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadDestinatario SET Ativo = 'X' WHERE Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET FisJur = 'J' WHERE FisJur IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET CnpjCpf = '00.000.000/0000-00' WHERE CnpjCpf IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET IeRg = 'ISENTO' WHERE IeRg IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Nome = 'SEM NOME' WHERE Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET NomeFat = 'SEM NOME' WHERE NomeFat IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Endereco = 'SEM ENDEREÇO'  WHERE Endereco IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Numero = 'S/N' WHERE Numero IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Bairro = 'CENTRO' WHERE Bairro IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Cep = '0000000' WHERE Cep IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Local = '00' WHERE Local IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE Cep SET Nome ='NÃO CADASTRADO',UF = 'XX' WHERE CODIGO= '00000000'": AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 2
    End If
    GoTo 5000
    If ListaCadastral.Selected(7) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " LIMPANDO A PLANILHA DE CUSTOS": DoEvents
        '************************************************************************************************************************
        SQL = " DELETE CadProdutoPlanilhaItem" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1
        '************************************************************************************************************************
        SQL = " DELETE CadProdutoPlanilhaMObra" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1
        '************************************************************************************************************************
        SQL = " DELETE CadProdutoPlanilha" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        XTermometro.Value = XTermometro.Value + 1
        '************************************************************************************************************************
        LblMens.Caption = " PLANILHA DE CUSTOS": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoPlanilha (" + Chr(13)
        SQL = SQL + " Produto            ," + Chr(13)
        SQL = SQL + " Barra              ," + Chr(13)
        SQL = SQL + " Quantidade         ," + Chr(13)
        SQL = SQL + " Fator              ," + Chr(13)
        SQL = SQL + " Rvc                ," + Chr(13)
        SQL = SQL + " Descarregar        ," + Chr(13)
        SQL = SQL + " Operacional        ," + Chr(13)
        SQL = SQL + " Impostos           ," + Chr(13)
        SQL = SQL + " Observacao         ," + Chr(13)
        SQL = SQL + " Usuario            ," + Chr(13)
        SQL = SQL + " UltimaAlteracao    ," + Chr(13)
        SQL = SQL + " TempoPrevisto      ," + Chr(13)
        SQL = SQL + " MaoObra            ," + Chr(13)
        SQL = SQL + " TotalIngredientes  ," + Chr(13)
        SQL = SQL + " TotalOperacional   ," + Chr(13)
        SQL = SQL + " Unitario           ," + Chr(13)
        SQL = SQL + " Total              ," + Chr(13)
        SQL = SQL + " CimpTempoPrevisto  ," + Chr(13)
        SQL = SQL + " CimpMaoObra        ," + Chr(13)
        SQL = SQL + " CimpIngredientes   ," + Chr(13)
        SQL = SQL + " CimpOperacional    ," + Chr(13)
        SQL = SQL + " CimpUnitario       ," + Chr(13)
        SQL = SQL + " CimpTotal          ," + Chr(13)
        SQL = SQL + " CustoTempoPrevisto ," + Chr(13)
        SQL = SQL + " CustoMaoObra       ," + Chr(13)
        SQL = SQL + " CustoIngredientes  ," + Chr(13)
        SQL = SQL + " CustoOperacional   ," + Chr(13)
        SQL = SQL + " CustoTotal         ," + Chr(13)
        SQL = SQL + " Preparo            ," + Chr(13)
        SQL = SQL + " Ajustado           ," + Chr(13)
        SQL = SQL + " Prioriedade        )" + Chr(13)
        SQL = SQL + " SELECT "
        SQL = SQL + " REPLACE(Trim(To_Char(Codigo/10,'00000.0')),'.','-') ," + Chr(13)   'Produto
        SQL = SQL + " TRIM(TO_CHAR(EAN,'000000000000'))," + Chr(13)                      'Barra
        SQL = SQL + " Rendimento," + Chr(13)                                             'Quantidade
        SQL = SQL + MSqlNum(1) + "," + Chr(13)                                           'Fator
        SQL = SQL + MSqlStr("C") + "," + Chr(13)                                         'Rvc
        SQL = SQL + " NULL," + Chr(13)                                                   'Descarregar
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'Operacional
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'Impostos
        SQL = SQL + MSqlStr("IMPORTADO BASE CHAVE REGISTRO:") + "||ChaveRegistro" + "," + Chr(13)   'Observacao
        SQL = SQL + MSqlStr(UsuarioOracle) + "," + Chr(13)                               'Usuario
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                          'UltimaAlteracao
        SQL = SQL + " NULL," + Chr(13)                                                   'TempoPrevisto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'MaoObra
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'TotalIngredientes
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'TotalOperacional
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'Unitario
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'Total
        SQL = SQL + " NULL," + Chr(13)                                                   'CimpTempoPrevisto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CimpMaoObra
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CimpIngredientes
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CimpOperacional
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CimpUnitario
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CimpTotal
        SQL = SQL + " NULL," + Chr(13)                                                   'CustoTempoPrevisto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CustoMaoObra
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CustoIngredientes
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CustoOperacional
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                           'CustoTotal
        SQL = SQL + " NULL," + Chr(13)                                                   'Preparo
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                          'Ajustado
        SQL = SQL + " NULL" + Chr(13)                                                    'Prioriedade
        SQL = SQL + " FROM VI_SL_COMPOSTOS" + Link + Chr(13)
        SQL = SQL + " WHERE REPLACE(TRIM(TO_CHAR(Codigo/10,'00000.0')),'.','-') IN (SELECT Codigo FROM CadProduto)    " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoPlanilhaItem (" + Chr(13)
        SQL = SQL + " Produto      , " + Chr(13)
        SQL = SQL + " Codigo       , " + Chr(13)
        SQL = SQL + " Quantidade   , " + Chr(13)
        SQL = SQL + " Unitario     , " + Chr(13)
        SQL = SQL + " Total        , " + Chr(13)
        SQL = SQL + " Rendimento   , " + Chr(13)
        SQL = SQL + " Custo        , " + Chr(13)
        SQL = SQL + " CustoImposto , " + Chr(13)
        SQL = SQL + " CustoTotal   ) " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " REPLACE(Trim(To_Char(C.Codigo/10,'00000.0')),'.','-'), " + Chr(13)     'Produto
        SQL = SQL + " REPLACE(Trim(To_Char(I.Ingrediente/10,'00000.0')),'.','-')," + Chr(13) 'Codigo
        SQL = SQL + " I.Quantidade," + Chr(13)                                               'Quantidade
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                               'Unitario
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                               'Total
        SQL = SQL + " I.Rendimento," + Chr(13)                                               'Rendimento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                               'Custo
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                               'CustoImposto
        SQL = SQL + MSqlNum(0) + Chr(13)                                                     'CustoTotal
        SQL = SQL + " FROM   VI_SL_COMPOSTOS" + Link + "  C," + Chr(13)
        SQL = SQL + "        VI_SL_COMPOSTOS_INGREDIENTES" + Link + "  I" + Chr(13)
        SQL = SQL + " WHERE  C.ChaveRegistro = I.ChaveRegistro   " + Chr(13)
        SQL = SQL + " AND   REPLACE(TRIM(TO_CHAR(C.Codigo/10,'00000.0')),'.','-') IN (SELECT Codigo FROM CadProduto)    " + Chr(13)
        SQL = SQL + " AND   REPLACE(TRIM(TO_CHAR(I.Ingrediente/10,'00000.0')),'.','-') IN (SELECT Codigo FROM CadProduto)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        LblMens.Caption = " AJUSTANDO CUSTOS DAS PLANILHA": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Produto FROM CadProdutoPlanilha ORDER BY Produto"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblConsPla = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPla.EOF) Then
            TblConsPla.MoveFirst
            SQL = " SELECT Codigo,Quantidade FROM CadProdutoPlanilhaItem WHERE Produto = " + MSqlStr(TblConsPla("Produto")) + " ORDER BY Codigo"
            Set TblConsPlaItem = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsPlaItem.EOF) Then
                TblConsPlaItem.MoveFirst
                While Not (TblConsPlaItem.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    Call VerEstoque("LivEstMovimento", TblWorkEmp("Empresa"), TblConsPlaItem("Codigo"), Format(TblWorkEmp("Empresa"), "DD/MM/YYYY"), "Final")
                    '************************************************************************************************************
                    SQL = " UPDATE CadProdutoPlanilhaItem SET" + Chr(13)
                    SQL = SQL + " Unitario = " + MSqlNum(EstoqueFimUni) + "," + Chr(13)                                       'Unitario
                    SQL = SQL + " Total = " + MSqlNum(TblConsPlaItem("Quantidade") * EstoqueFimUni) + "," + Chr(13)           'Total
                    SQL = SQL + " Custo = " + MSqlNum(EstoqueFimUni) + "," + Chr(13)                                          'Custo
                    SQL = SQL + " CustoImposto = " + MSqlNum(EstoqueFimUni) + "," + Chr(13)                                   'CustoImposto
                    SQL = SQL + " CustoTotal = " + MSqlNum(TblConsPlaItem("Quantidade") * EstoqueFimUni) + Chr(13)            'CustoTotal
                    SQL = SQL + " WHERE Produto = " + MSqlStr(TblConsPla("Produto")) + Chr(13)
                    SQL = SQL + " AND   Codigo = " + MSqlStr(TblConsPlaItem("Codigo"))
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblConsPlaItem.MoveNext
                Wend
                Set TblConsPlaItem = Nothing
                TblConsPla.MoveNext
            End If
        End If
        Set TblConsPla = Nothing
    End If
5000
    If ListaCadastral.Selected(5) = True Then
        AtualizaCepFornecedor
    End If
    If ListaCadastral.Selected(3) = True Then
        AtualizaCepDestinatario
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Max
    '****************************************************************************************************************************
    XTermometro.Visible = False
    LblMens.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja verificar inconsistências no cadastro?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Msg = vbYes Then
        VerificaInconsistencia
    End If
    '****************************************************************************************************************************
    LibUnLock
    '****************************************************************************************************************************
ExitSub:
    SQL = " UPDATE Cep SET Nome ='NÃO CADASTRADO',UF = 'XX' WHERE CODIGO= '00000000'": AbreTabela.SqlSELECT (SQL)
    FraCarga.Visible = True
    FraData.Visible = True
    '****************************************************************************************************************************
    FraCod.Enabled = True
    FraData.Enabled = True
    '****************************************************************************************************************************
    CmdCadastrais.Enabled = True
    cmdLiberar.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub AjustaCep()
        '************************************************************************************************************************
        LblMens.Caption = " AJUSTANDO CADASTROS DE CEPS": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO Cep (Codigo,Nome,ENDereco,Bairro,UF,Pais)" + Chr(13)
        SQL = SQL + " SELECT LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')," + Chr(13)
        SQL = SQL + "        SUBSTR(V.Cidade,1,45)," + Chr(13)
        SQL = SQL + "        SUBSTR(V.ENDereco,1,65)," + Chr(13)
        SQL = SQL + "        SUBSTR(V.Bairro,1,130)," + Chr(13)
        SQL = SQL + "        SUBSTR(V.Estado,1,2)," + Chr(13)
        SQL = SQL + "        LPAD(V.Codigo_Pais,4,'0')" + Chr(13)
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + " V" + Chr(13)
        SQL = SQL + " WHERE REPLACE(V.Codigo, '-', '') IN (SELECT REPLACE(Codigo, '-', '') FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + Chr(13)
        SQL = SQL + "                   WHERE LENGTH(REPLACE(Codigo, '-', ''))= 8" + Chr(13)
        SQL = SQL + "                   AND REPLACE(Codigo, '-', '') IN (" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadDestinatario" + Chr(13)
        SQL = SQL + "                                   UNION" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadFornecedor" + Chr(13)
        SQL = SQL + "                                   UNION" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadEmpresa" + Chr(13)
        SQL = SQL + "                                 )" + Chr(13)
        SQL = SQL + "                   MINUS" + Chr(13)
        SQL = SQL + "                   SELECT Codigo FROM Cep" + Chr(13)
        SQL = SQL + "                 )"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE Cep C SET" + Chr(13)
        SQL = SQL + " (C.Nome,C.Endereco,C.Bairro,C.UF,C.Pais) =  (SELECT SUBSTR(V.Cidade,1,45)," + Chr(13)
        SQL = SQL + "                                                     SUBSTR(V.Endereco,1,65)," + Chr(13)
        SQL = SQL + "                                                     SUBSTR(V.Bairro,1,130)," + Chr(13)
        SQL = SQL + "                                                     SUBSTR(V.Estado,1,2)," + Chr(13)
        SQL = SQL + "                                                     LPAD(V.Codigo_Pais,4,'0')" + Chr(13)
        SQL = SQL + "                                             FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + "  V" + Chr(13)
        SQL = SQL + "                                             WHERE C.Codigo=LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')" + Chr(13)
        SQL = SQL + "                                             AND   C.Nome||C.Endereco||C.Bairro||C.UF||C.Pais<>SUBSTR(V.Cidade,1,45)||SUBSTR(V.Endereco,1,65)||SUBSTR(V.Bairro,1,130)||SUBSTR(V.Estado,1,2)||LPAD(V.Codigo_Pais,4,'0')" + Chr(13)
        SQL = SQL + "                                             )" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "         FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + "  V" + Chr(13)
        SQL = SQL + "         WHERE C.Codigo = LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')" + Chr(13)
        SQL = SQL + "         AND   C.Nome||C.Endereco||C.Bairro||C.UF||C.Pais<>SUBSTR(V.Cidade,1,45)||SUBSTR(V.Endereco,1,65)||SUBSTR(V.Bairro,1,130)||SUBSTR(V.Estado,1,2)||LPAD(V.Codigo_Pais,4,'0')" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE Cep C SET" + Chr(13)
        SQL = SQL + " (C.Nome,C.UF) =  (SELECT SUBSTR(M.Nome,1,45)," + Chr(13)
        SQL = SQL + "                   SUBSTR(M.UF,1,2)" + Chr(13)
        SQL = SQL + "                   FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + "  V," + Chr(13)
        SQL = SQL + "                         CadMunicipio M" + Chr(13)
        SQL = SQL + "                   WHERE M.Codigo = SubStr(V.CodIbge,1,2)||'-'||SubStr(V.CodIbge,3,5)" + Chr(13)
        SQL = SQL + "                   AND   C.Codigo=LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')" + Chr(13)
        SQL = SQL + "                   AND   C.Nome||C.Uf<>SUBSTR(M.Nome,1,45)||SUBSTR(M.UF,1,2)" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "                   FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + "  V," + Chr(13)
        SQL = SQL + "                         CadMunicipio M" + Chr(13)
        SQL = SQL + "                   WHERE M.Codigo = SubStr(V.CodIbge,1,2)||'-'||SubStr(V.CodIbge,3,5)" + Chr(13)
        SQL = SQL + "                   AND   C.Codigo=LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')" + Chr(13)
        SQL = SQL + "                   AND   C.Nome||C.Uf<>SUBSTR(M.Nome,1,45)||SUBSTR(M.UF,1,2)" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE CEP SET Nome = TRIM(NOME)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE CEP SET Nome = 'NÃO CADASTRADO' WHERE Nome IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE CEP SET UF = 'SP' WHERE UF IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " DROP TABLE " + UsuarioOracle + ".CepAjTmp" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".CepAjTmp AS" + Chr(13)
        SQL = SQL + " SELECT Codigo,Nome,UF,Nome AS NomeMun,UF AS UfMun" + Chr(13)
        SQL = SQL + " FROM Cep" + Chr(13)
        SQL = SQL + " WHERE (Nome,UF) IN (" + Chr(13)
        SQL = SQL + "                     SELECT Nome,UF FROM Cep" + Chr(13)
        SQL = SQL + "                     MINUS" + Chr(13)
        SQL = SQL + "                     SELECT Nome,UF FROM CadMunicipio" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO CadMunicipio" + Chr(13)
        SQL = SQL + " SELECT SUBSTR(Codigo,1,2)||'-'||SUBSTR(Codigo,3),Nome,UF" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT '0'||LPAD(Ascii(SUBSTR(UF,1,1)),3,'0')||LPAD(Ascii(SUBSTR(UF,2,1)),3,'0') AS Codigo,'NÃO CADASTRADO' AS Nome,UF" + Chr(13)
        SQL = SQL + "       FROM " + UsuarioOracle + ".CepAjTmp" + Chr(13)
        SQL = SQL + "       WHERE Nome = 'NÃO CADASTRADO'" + Chr(13)
        SQL = SQL + "       MINUS" + Chr(13)
        SQL = SQL + "       SELECT Codigo,Nome,UF FROM CadMunicipio" + Chr(13)
        SQL = SQL + "      )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + UsuarioOracle + ".CepAjTmp X SET" + Chr(13)
        SQL = SQL + " (X.NomeMun,X.UfMun) = (SELECT M.Nome,M.UF" + Chr(13)
        SQL = SQL + "                        FROM CadMunicipio M" + Chr(13)
        SQL = SQL + "                        WHERE Translate(M.Nome,CHR(194)||'ÀÁÁÃÄÇÈÉÊËÌÍÎÏÒÓÔÕÖÙÚÛÜº', 'A'||'AAAAACEEEEIIIIOOOOOUUUU.')||M.UF = X.Nome||X.UF" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "         FROM  CadMunicipio M" + Chr(13)
        SQL = SQL + "         WHERE Translate(M.Nome,CHR(194)||'ÀÁÁÃÄÇÈÉÊËÌÍÎÏÒÓÔÕÖÙÚÛÜº', 'A'||'AAAAACEEEEIIIIOOOOOUUUU.')||M.UF = X.Nome||X.UF" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE Cep C SET" + Chr(13)
        SQL = SQL + " (C.Nome,C.UF) = (SELECT T.NomeMun,T.UfMun" + Chr(13)
        SQL = SQL + "                  FROM   " + UsuarioOracle + ".CepAjTmp T" + Chr(13)
        SQL = SQL + "                  WHERE  C.Codigo = T.Codigo" + Chr(13)
        SQL = SQL + "                  AND    NomeMun IS NOT NULL" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "         FROM   " + UsuarioOracle + ".CepAjTmp T" + Chr(13)
        SQL = SQL + "         WHERE  C.Codigo = T.Codigo" + Chr(13)
        SQL = SQL + "         AND    NomeMun IS NOT NULL" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE  " + CaminhoSistemaTerceiros + ".Cep" + Link + " C SET" + Chr(13)
        SQL = SQL + " (C.Cidade,C.Estado) = (SELECT T.Nome,T.Uf" + Chr(13)
        SQL = SQL + "                      FROM   Cep T" + Chr(13)
        SQL = SQL + "                      WHERE  C.Codigo = SUBSTR(T.Codigo,1,5)||'-'||SUBSTR(T.Codigo,6,3)" + Chr(13)
        SQL = SQL + "                      AND    C.Cidade <> T.Nome" + Chr(13)
        SQL = SQL + "                      AND    C.Estado <> T.Uf" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "         FROM   Cep T" + Chr(13)
        SQL = SQL + "         WHERE  C.Codigo = SUBSTR(T.Codigo,1,5)||'-'||SUBSTR(T.Codigo,6,3)" + Chr(13)
        SQL = SQL + "         AND    C.Cidade <> T.Nome" + Chr(13)
        SQL = SQL + "         AND    C.Estado <> T.Uf" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
End Sub
Function BlqTest(ByVal Cadastro As Boolean) As Boolean
    '****************************************************************************************************************************
    ListaBlq.Clear
    '****************************************************************************************************************************
    If Cadastro = True Then
        Codigo = "000"
        SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr("000")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Codigo = TblCons("Codigo")
                Usuario = TblCons("Usuario")
                Empresa = TblCons("Empresa")
                Data = Format(TblCons("Data"), "DD/MM/YYYY")
                Hora = TblCons("Hora")
                If Codigo = "000" Then Sistema = "CADASTRO      "
                ListaBlq.AddItem (Codigo + "-" + Sistema + "INICIADO:" + Data + "-" + Hora + " Empresa " + Empresa + " POR " + Usuario)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    Else
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
                For Cod = 1 To 6
                    If ChkTipo(Cod).Value = 1 Then
                        Codigo = PFormat(Cod, "###")
                        SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr(Codigo)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then
                            TblCons.MoveFirst
                            While Not (TblCons.EOF)
                                Codigo = TblCons("Codigo")
                                Usuario = TblCons("Usuario")
                                Empresa = TblCons("Empresa")
                                Data = Format(TblCons("Data"), "DD/MM/YYYY")
                                Hora = TblCons("Hora")
                                If Codigo = "000" Then Sistema = "CADASTRO      "
                                If Codigo = "001" Then Sistema = "ENTRADAS-GEMS "
                                If Codigo = "002" Then Sistema = "FATURAMENTO   "
                                If Codigo = "003" Then Sistema = "VENDA-ECF/SAT "
                                If Codigo = "004" Then Sistema = "MIPS-GEMS     "
                                If Codigo = "005" Then Sistema = "CARTÕES       "
                                If Codigo = "006" Then Sistema = "INVENTÁRIO    "
                                ListaBlq.AddItem (Codigo + "-" + Sistema + "INICIADO:" + Data + "-" + Hora + " Empresa " + Empresa + " POR " + Usuario)
                                TblCons.MoveNext
                            Wend
                        End If
                        '********************************************************************************************************
                        Set TblCons = Nothing
                        '********************************************************************************************************
                    End If
                Next Cod
            End If
        Next Emp
    End If
    '****************************************************************************************************************************
    If ListaBlq.ListCount > 0 Then
        BlqTest = True
        FraBlock.Visible = True
        CmdBlqSair.SetFocus
        Exit Function
    End If
    '****************************************************************************************************************************
    For A = 0 To 9999
         BlqChave(A) = ""
    Next A
    '****************************************************************************************************************************
    If Cadastro = True Then
        Codigo = "000"
        LibLock Codigo, TblWorkEmp("Empresa")
    Else
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
                For Cod = 1 To 6
                    If ChkTipo(Cod).Value = 1 Then
                        Codigo = PFormat(Cod, "###")
                        LibLock Codigo, EmpresaBase
                    End If
                Next Cod
            End If
        Next Emp
    End If
    '****************************************************************************************************************************
    BlqTest = False
    '****************************************************************************************************************************
End Function
Function LibLock(ByVal Codigo As String, ByVal Empresa As String)
    SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr(Codigo)
    If MVal(Empresa) <> 0 Then
       SQL = SQL + "  AND Empresa = " + MSqlStr(Empresa)
    End If
    Set TblConsLibLock = AbreTabela.SqlSELECT(SQL)
    If TblConsLibLock.EOF Then
        LibLock = False
        SQL = " INSERT INTO LivOperRxSuperusLib (Codigo,Empresa,Usuario,Data,Hora)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
        SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
        SQL = SQL + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + MsqlDat(Date) + "," + Chr(13)
        SQL = SQL + MSqlStr(Left(Time, 5)) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        For A = 0 To 9999
            If BlqChave(A) = "" Then
               BlqChave(A) = Codigo + Empresa
               Exit For
            End If
        Next A
        '***********************************************************************************************************************
    End If
    Set TblConsLibLock = Nothing
End Function
Function LibUnLock()
    '****************************************************************************************************************************
    For A = 0 To 9999
        If BlqChave(A) <> "" Then
            Codigo = Left(BlqChave(A), 3)
            Empresa = Right(BlqChave(A), 2)
            SQL = " DELETE LivOperRxSuperusLib" + Chr(13)
            SQL = SQL + "  WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
            If MVal(Empresa) <> 0 Then
                SQL = SQL + "  AND Empresa = " + MSqlStr(Empresa)
            End If
            AbreTabela.SqlSELECT (SQL)
            BlqChave(A) = ""
        End If
    Next A
    '****************************************************************************************************************************
End Function
Private Sub AtualizaCepFornecedor()
    '****************************************************************************************************************************
    LblMens.Caption = " AJUSTANDO CEPS FORNECEDORES": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT D.Codigo AS Codigo,REPLACE(M.Codigo,'-','') AS Municipio,D.CEP,TRIM(SUBSTR(M.Nome,1,45)) AS Nome,M.UF" + Chr(13)
    SQL = SQL + " FROM CadFornecedor D," + Chr(13)
    SQL = SQL + "  CadMunicipio M," + Chr(13)
    SQL = SQL + "  Cep C" + Chr(13)
    SQL = SQL + "  WHERE D.Cep=C.Codigo" + Chr(13)
    SQL = SQL + "  AND   NVL(D.Cep,'00000000') <> '00000000'" + Chr(13)
    SQL = SQL + "  AND D.CodMunicipio=REPLACE(M.Codigo,'-','')"
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 1
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    If Not (TblConsCep.EOF) Then
        TblConsCep.MoveFirst
        While Not (TblConsCep.EOF)
                '********************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '********************************************************************************************************************
                Cep = TblConsCep("Cep")
                If MVal(Cep) = 0 Then
                   SQL = " SELECT Codigo FROM CepPadrao" + Chr(13)
                   SQL = SQL + " WHERE Nome = " + MSqlStr(TblConsCep("Nome")) + Chr(13)
                   SQL = SQL + " AND   Uf   = " + MSqlStr(TblConsCep("Uf")) + Chr(13)
                   Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
                   If Not (TblCepPadrao.EOF) Then
                        Cep = TblCepPadrao("Codigo")
                        CepPadrao = Cep: VerCepPadrao
                        SQL = " UPDATE CadFornecedor SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(Cep) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   Else
                        Cep = "9" + TblConsCep("Municipio")
                        SQL = " SELECT Codigo FROM Cep" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(Cep)
                        Set TblCepNormal = AbreTabela.SqlSELECT(SQL)
                        If TblCepNormal.EOF Then
                            SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais)" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(Cep) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Nome")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Uf")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        SQL = " UPDATE CadFornecedor SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(Cep) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Set TblCep = Nothing
                End If
                TblConsCep.MoveNext
           Wend
    End If
    Set TblConsCep = Nothing
    Termometro.Visible = False
End Sub
Private Sub AtualizaCepDestinatario()
    '****************************************************************************************************************************
    LblMens.Caption = " AJUSTANDO CEPS Destinatarios": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT D.Codigo AS Codigo,REPLACE(M.Codigo,'-','') AS Municipio,D.CEP,TRIM(SUBSTR(M.Nome,1,45)) AS Nome,M.UF" + Chr(13)
    SQL = SQL + " FROM CadDestinatario D," + Chr(13)
    SQL = SQL + "  CadMunicipio M," + Chr(13)
    SQL = SQL + "  Cep C" + Chr(13)
    SQL = SQL + "  WHERE D.Cep=C.Codigo" + Chr(13)
    SQL = SQL + "  AND   NVL(D.Cep,'00000000') <> '00000000'" + Chr(13)
    SQL = SQL + "  AND D.CodMunicipio=REPLACE(M.Codigo,'-','')"
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 1
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    If Not (TblConsCep.EOF) Then
        TblConsCep.MoveFirst
        While Not (TblConsCep.EOF)
                '********************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '********************************************************************************************************************
                Cep = TblConsCep("Cep")
                If MVal(Cep) = 0 Then
                   SQL = " SELECT Codigo FROM CepPadrao" + Chr(13)
                   SQL = SQL + " WHERE Nome = " + MSqlStr(TblConsCep("Nome")) + Chr(13)
                   SQL = SQL + " AND   Uf   = " + MSqlStr(TblConsCep("Uf")) + Chr(13)
                   Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
                   If Not (TblCepPadrao.EOF) Then
                        Cep = TblCepPadrao("Codigo")
                        CepPadrao = Cep: VerCepPadrao
                        SQL = " UPDATE CadDestinatario SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(Cep) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   Else
                        Cep = "9" + TblConsCep("Municipio")
                        SQL = " SELECT Codigo FROM Cep" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(Cep)
                        Set TblCepNormal = AbreTabela.SqlSELECT(SQL)
                        If TblCepNormal.EOF Then
                            SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais)" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(Cep) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Nome")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Uf")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        SQL = " UPDATE CadDestinatario SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(Cep) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Set TblCep = Nothing
                End If
                TblConsCep.MoveNext
           Wend
    End If
    Set TblConsCep = Nothing
    Termometro.Visible = False
End Sub
'********************************************************************************************************************************
Private Sub GemsAnalise()
    '****************************************************************************************************************************
    SQL = "SELECT G.Registro,G.RegFiscal AS ChaveRegistro,G.Data,G.Documento,G.DocumentoEmitente AS Emitente,F.Nome" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   SituacaoDocFiscal= '00'" + Chr(13)
    SQL = SQL + " AND   Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                   MINUS" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM EstGemsItem" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + " ORDER BY G.Data,G.DOcumento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "SEMPRODUTO.TXT" For Output As #1
        Print #1, "ENTRADAS SEM PRODUTO ..."
        Print #1, "-------------------------"
        Print #1, MCenterSt("REGISTRO", 18);
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 10);
        Print #1, MCenterSt("EMITENTE", 10);
        Print #1, MLeftSt("NOME", 50)
        Print #1,
        While Not (TblCons.EOF)
            Print #1, MCenterSt(TblCons("REGISTRO"), 18);
            Print #1, MCenterSt(TblCons("CHAVEREGISTRO"), 15);
            Print #1, MCenterSt(TblCons("DATA"), 12);
            Print #1, MCenterSt(TblCons("DOCUMENTO"), 10);
            Print #1, MCenterSt(TblCons("EMITENTE"), 10);
            Print #1, MLeftSt(TblCons("NOME"), 50)
            TblCons.MoveNext
        Wend
        Close
        RetVal = Shell("NOTEPAD.EXE " + PastaLinner + "SEMPRODUTO.TXT", vbMaximizedFocus)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function GemsAnaliseFk() As Boolean
    '****************************************************************************************************************************
    If ChkFk.Value = False Then Exit Function
    '****************************************************************************************************************************
    ErroOk = False
    GemsAnaliseFk = False
    Open PastaLinner + "ANALISE.TXT" For Output As #1
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CFOP ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.Cfop,'NULO') As Cfop" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.Cfop,'X') NOT IN (SELECT Codigo FROM LivCfop)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CFOP INVALIDO"
        Print #1, "--------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CFOP", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("Cfop"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST ICMS ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIcms,'NULO') As CstIcms" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIcms,'X') NOT IN (SELECT Codigo FROM LivSTributaria)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST ICMS INVALIDO"
        Print #1, "------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CSTICMS", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIcms"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST PIS/COFINS ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstPis,'NULO') As CstPis" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstPis,'X') NOT IN (SELECT Codigo FROM LivSTributariaPisCofins)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST PIS/COFINS INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST PIS/COFINS", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstPis"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
       '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST IPI ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIpi,'NULO') As CstIpi" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIpi,'X') NOT IN (SELECT Codigo FROM LivSTributariaIpi)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST IPI INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST IPI", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIpi"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ErroOk = True Then
        Arq = PastaLinner + "ANALISE.TXT"
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "Notepad.Exe " + Arq, 1, 1
        Set Chamada = Nothing
    End If
    '****************************************************************************************************************************
End Function
'********************************************************************************************************************************
Private Sub Gems()
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim ChvRegistro As Integer
    Dim VerEstProc As Integer
    Dim TipoGems As String
    '****************************************************************************************************************************
    Sistema = "Gems"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    If GemsAnaliseFk = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT GerarC195 FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    Set TblLivCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    GerarC195 = MNull(TblLivCadEmpresaAux("GerarC195"))
    Set TblLivCadEmpresaAux = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('1','2') " + Chr(13)
    '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
        SQL = SQL + " AND (" + Chr(13)
        For A = 0 To ListaChave.ListCount - 1
            If A = 0 Then
                SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
            Else
                SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
            End If
        Next A
        SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
            
        SQL = "SELECT COUNT(*) FROM CombVincGems " + Chr(13)
        SQL = SQL + " WHERE Registro IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        SQL = SQL + "                  )"
        Set TblConsPosto = AbreTabela.SqlSELECT(SQL)
        If TblConsPosto(0) <> 0 Then
            '****************************************************************************************************************************
            Screen.MousePointer = 0
            '****************************************************************************************************************************
            Ms = ""
            Ms = Ms + "EXISTE(M) " + CStr(TblConsPosto(0)) + " REGISTRO(S) VINCULADO(S)" + Chr(13) + Chr(13)
            Ms = Ms + "AO TANQUE QUE SERÁ(ÃO) EXCLUIDO(S)" + Chr(13) + Chr(13)
            Ms = Ms + "E DEVERÁ(ÃO) SER(EM) VINCULADO(S)" + Chr(13)
            Ms = Ms + "NOVAMENTE ..." + Chr(13) + Chr(13)
            Msg = MsgBox(Ms + "DESEJA REALMENTE PROSSEGUIR ???", vbExclamation + vbYesNo, "Atenção!")
            If Msg = vbYes Then
                SQL = "DELETE  CombVincGems " + Chr(13)
                SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
                SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
                SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
                SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
                SQL = SQL + "                   )"
                AbreTabela.SqlSELECT (SQL)
           Else
              ImportacaoOk = False
              Exit Sub
           End If
        End If
        Set TblConsPosto = Nothing
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Sequence = UCase("Linner.Seq_EstGems" + EmpresaBase)
    EstGemsSequence (Sequence)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlNum(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   (ValorTotal > " + MSqlNum(0) + " OR SITUADOCFISCAL IN (" + MSqlNum(6) + ", " + MSqlNum(8) + ")" + ")" + Chr(13)
    SQL = SQL + " AND   (TipoNotaMov,TipoNota,ChaveRegistro)" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT SUBSTR(RegFiscal,1,1) AS TipoNotaMov,SUBSTR(RegFiscal,2,1) AS TipoNota,SUBSTR(RegFiscal,3) AS ChaveRegistro FROM EstGems " + Chr(13)
    SQL = SQL + "                                      WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                      AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
        SQL = SQL + " AND (" + Chr(13)
        For A = 0 To ListaChave.ListCount - 1
            If A = 0 Then
                SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
            Else
                SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
            End If
        Next A
        SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        XTermometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
100
        '********************************************************************************************************************
        SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
        Set TblEstGems = Nothing
        '********************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems"
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        Set TblConsEstgemsTeste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEstgemsTeste.EOF) Then
            Set TblConsEstgemsTeste = Nothing
            GoTo 100
        End If
        Set TblConsEstgemsTeste = Nothing
        '************************************************************************************************************************
        '***************************************** SPED *************************************************************************
        '************************************************************************************************************************
        Importacao = PFormat(MNull(TblConsEstgems("CodDocImp")), "#")
        ImportacaoNumero = Left(MNull(TblConsEstgems("NumDocImp")), 10)
        ImportacaoDrawBack = MNull(TblConsEstgems("Num_AcDraw"))
        '************************************************************************************************************************
        IndPgto = MNull(TblConsEstgems("Ind_Pagto"))
        '************************************************************************************************************************
        ChaveNfe = MNull(TblConsEstgems("NumeroNotaE"))
        ChaveCte = ""
        If (TblConsEstgems("CodModFiscal") = "57") Or (TblConsEstgems("CodModFiscal") = "67") Then
            ChaveCte = MNull(TblConsEstgems("NumeroNotaE"))
            ChaveNfe = ""
        End If
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        Data = TblConsEstgems("Data")
        Prazo = "0"
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Empresa")), "####"), "Emp"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = Right(TblConsEstgems("Cfop"), 3)
        '************************************************************************************************************************
        If CfopTr = "151" Then CfopTrOk = True
        If CfopTr = "152" Then CfopTrOk = True
        If CfopTr = "153" Then CfopTrOk = True
        If CfopTr = "154" Then CfopTrOk = True
        If CfopTr = "408" Then CfopTrOk = True
        If CfopTr = "409" Then CfopTrOk = True
        If CfopTr = "552" Then CfopTrOk = True
        If CfopTr = "557" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "1"
            'EmpresaEntrada = PFormat(TblConsEstGems("Empresa"), "##")
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Empresa")), "####"), "Emp"), "##")
            EmpresaSaida = ""
        Else
            TipoGems = "2"
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Empresa")), "####"), "Emp"), "##")
            '********************************************************************************************************************
            SQL = " SELECT E.Codigo FROM CadEmpresa E,CadFornecedor F, CodPessoas P " + Chr(13)
            SQL = SQL + " WHERE E.Cnpj = F.CnpjCpf" + Chr(13)
            SQL = SQL + " AND   P.Codigo = F.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Pessoas = " + MSqlStr(TblConsEstgems("Fornecedor"))
            SQL = SQL + " AND   P.Tipo = " + MSqlStr("FOR") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Me.Hide
                MsgBox "NÃO CADASTRADO FORNECEDOR " + Chr(13) + Chr(13) + "     CÓDIGO : " + CStr(TblConsEstgems("Fornecedor")) + " COMO LOJA" + Chr(13) + Chr(13) + "CFOP TRANSFERENCIA : " + TblConsEstgems("Cfop") + Chr(13) + Chr(13) + "    CHAVE REGISTRO:" + CStr(TblConsEstgems("ChaveRegistro")) + Chr(13) + Chr(13) + " DOCUMENTO:" + TblConsEstgems("NumDoc") + " " + Format(TblConsEstgems("Data"), "DD/MM/YY"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                ImportacaoCancelada = True: Exit Sub
                GoTo 1000
            End If
            '********************************************************************************************************************
            EmpresaSaida = TblCons(0)
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsEstgems("NumDoc"), "999######")
        DocumentoSerie = MNull(TblConsEstgems("SerieDoc"))
        DocumentoEspecie = Vinculo_ModeloFiscal(MNull(TblConsEstgems("CodModFiscal")))
        If DocumentoEspecie = "" Then DocumentoEspecie = "NF"
        DocumentoData = TblConsEstgems("DataEmissao")
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsEstgems("Fornecedor")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox " Fornecedor não importado: " + MSqlNum(TblConsEstgems("Fornecedor")) + "! Importe Dados Cadastrais!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
        Else
            DocumentoEmitente = TblCons("Codigo")
        End If
        '************************************************************************************************************************
        SQL = " SELECT CnpjCpf FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
        Else
            If TipoGems = "1" Then
                Me.Hide
                MsgBox "NÃO CADASTRADO FORNECEDOR " + Chr(13) + Chr(13) + "     CÓDIGO : " + CStr(TblConsEstgems("Fornecedor")) + Chr(13) + Chr(13) + "    CHAVE REGISTRO:" + CStr(TblConsEstgems("ChaveRegistro")) + Chr(13) + Chr(13) + " DOCUMENTO:" + TblConsEstgems("NumDoc") + " " + Format(TblConsEstgems("Data"), "DD/MM/YY"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                ImportacaoCancelada = True: Exit Sub
                GoTo 1000
            End If
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        TipoMovimento = PFormat(TblConsEstgems("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = PFormat(MNull(TblConsEstgems("Cfop")), "{####}")
        Ipi = MVal(TblConsEstgems("ValorIpi"))
        Icms = MVal(TblConsEstgems("ValorIcms"))
        IcmsDevido = MVal(TblConsEstgems("ValorIcmsDevido"))
        '************************************************************************************************************************
        If IsNull(TblConsEstgems("TipoNota")) Then
            MsgBox "Nota não importada numero " + TblConsEstgems("NumDoc") + "!" + Chr(13) + "A mesma consta sem tipo da nota revise e importe novamente. ", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '************************************************************************************************************************
        SQL = " SELECT SUM(ValorIcmsSt),MAX(Class_Servico) FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        IcmsSt = TblCons(0)
        CodServico = MNull(TblCons(1))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SegFrete = MVal(TblConsEstgems("ValorSeguro")) + MVal(TblConsEstgems("ValorFrete"))
        DespAces = MVal(TblConsEstgems("DespesasAcessoriasValor")) + MVal(TblConsEstgems("DespAces"))
        DespDiversas = 0
        Desconto = MVal(TblConsEstgems("Desconto"))
        DescontoProduto = 0
        PautaFiscal = MVal(TblConsEstgems("ValorPautaFiscal"))
        AReceber = 0
        BaseIpi = MVal(TblConsEstgems("BaseIpi"))
        BaseIcms = MVal(TblConsEstgems("BaseIcms"))
        ValorContabil = MVal(TblConsEstgems("ValorTotal"))
        ValorTotal = MVal(TblConsEstgems("ValorTotal"))
        TransfSaldoIcms = MVal(PFormat(TblConsEstgems("TransfSaldoIcms"), "9999999999#,####"))
        SITUACAODOCFISCAL = PFormat(TblConsEstgems("SituaDocFiscal"), "##")
        SituaDocFiscal = ""
        If Not IsNull(PFormat(TblConsEstgems("SituaDocFiscal"), "##")) Then
            If MVal(TblConsEstgems("SituaDocFiscal")) = 6 Then
                SituaDocFiscal = " COMPLEMENTAR"
            End If
        End If
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsEstgems("TipoNotaMov") + TblConsEstgems("TipoNota") + PFormat(TblConsEstgems("ChaveRegistro"), "#########") + SituaDocFiscal
        '************************************************************************************************************************
        ObsFiscal = ""
        If GerarC195 = "X" Then
            SQL = " SELECT SUM(ValorIcmsSt) AS ValorIcmsSt,SUM(Ipi) AS ValorIpi FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
            SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ValorIcmsSt = TblCons("ValorIcmsSt")
            ValorIpi = TblCons("ValorIpi")
            Set TblCons = Nothing
            If ValorIcmsSt <> 0 Then
                ObsFiscal = ObsFiscal + "VALOR DO ST - R$ " + Trim(MFormat(ValorIcmsSt, "99999999#,##"))
            End If
            If ValorIpi <> 0 Then
                ObsFiscal = ObsFiscal + " VALOR DO IPI - R$ " + Trim(MFormat(ValorIpi, "99999999#,##"))
            End If
            Set TblCons = Nothing
            ObsFiscal = Trim(ObsFiscal)
        Else
            '********************************************************************************************************************
            ObsFiscal = ""
            SQL = " SELECT ObsFiscal FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_FISCAL" + Link + Chr(13)
            SQL = SQL + " WHERE NumeroNota = " + MSqlStr(TblConsEstgems("NumDoc")) + Chr(13)
            SQL = SQL + " AND ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
            SQL = SQL + " AND ObsFiscal IS NOT NULL " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                ObsFiscal = Left(MNull(TblCons("ObsFiscal")), 150)
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        INFComplementar = ""
        SQL = " SELECT InfoFiscal FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_INF_FISCAL" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND InfoFiscal IS NOT NULL "
        SQL = SQL + " AND NumeroNota = " + MSqlStr(TblConsEstgems("NumDoc")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not TblCons.EOF
                INFComplementar = INFComplementar + MNull(Trim(TblCons("InfoFiscal"))) + ", "
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        INFComplementar = Left(MNull(INFComplementar), 150)
        '************************************************************************************************************************
        ContabilCalcular = ""
        ProprioTerceiros = ""
        'U -> Produtor Rural, Z -> Devolução, Para notas de faturamento com efeito de entrada  ,D -> Retorno de devolução
        If TblConsEstgems("TipoNota") = "U" Or TblConsEstgems("TipoNota") = "Z" Or TblConsEstgems("TipoNota") = "D" Then
            ProprioTerceiros = "P"
        Else
            ProprioTerceiros = "T"
        End If
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = MVal(TblConsEstgems("AliquotaFrete"))
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        PagarCalcular = ""
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        FiscaisCalcular = ""
        GnreValor = MVal(TblConsEstgems("GnreValor"))
        GnreData = TblConsEstgems("GnreData")
        GareValor = MVal(TblConsEstgems("GareValor"))
        If MNull(TblConsEstgems("Gnre")) <> "" Then
            GarePagamento = TblConsEstgems("GnrePagto")
            GareDocumento = TblConsEstgems("Gnre")
            GareAutenticacao = TblConsEstgems("GnreAutent")
        Else
            GarePagamento = TblConsEstgems("GarePagto")
            GareDocumento = TblConsEstgems("Gare")
            GareAutenticacao = TblConsEstgems("GareAutent")
        End If
        GareNaoCalc = ""
        '************************************************************************************************************************
        RegFiscal = TblConsEstgems("TipoNotaMov") + TblConsEstgems("TipoNota") + PFormat(TblConsEstgems("ChaveRegistro"), "########")
        '************************************************************************************************************************
        '***************************************** PIS COFINS RETIDO ************************************************************
        '************************************************************************************************************************
        PisRetFonte = TblConsEstgems("PisRetido")
        CofinsRetFonte = TblConsEstgems("CofinsRetido")
        '************************************************************************************************************************
        SQL = " SELECT Empresa, Documento, DocumentoData, DocumentoEspecie, TipoMovimento, Data FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
        SQL = SQL + " AND TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
        SQL = SQL + " AND TipoGems = " + MSqlStr(TipoGems) + Chr(13)
        SQL = SQL + " AND Documento = " + MSqlStr(Trim(Documento)) + Chr(13)
        SQL = SQL + " AND DocumentoData = " + MsqlDat(DocumentoData) + Chr(13)
        SQL = SQL + " AND DocumentoEspecie = " + MSqlStr(DocumentoEspecie) + Chr(13)
        SQL = SQL + " AND DocumentoEmitente = " + MSqlStr(DocumentoEmitente) + Chr(13)
        SQL = SQL + " AND DocumentoSerie = " + MSqlStr(DocumentoSerie) + Chr(13)
        Set TblCons1 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1.EOF) Then
            MsgBox "Nota Não Importada!" + Chr(13) + "Empresa: " + CStr(Empresa) + Chr(13) + "Nota: " + CStr(Trim(Documento)) + Chr(13) + "Data Emissão: " + CStr(DocumentoData) + Chr(13) + "Data Lançamento: " + CStr(TblCons1("Data")) + Chr(13) + "Serie: " + CStr(DocumentoSerie) + Chr(13) + "Fornecedor: " + CStr(DocumentoEmitente) + Chr(13) + "Já Existe o Registro ... Verifique!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '************************************************************************************************************************
        
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            If Cfop = "" Then Cfop = "EM BRANCO "
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP: " + Cfop + Chr(13) + "Nota: " + CStr(Trim(Documento)) + Chr(13) + "Data Emissão: " + CStr(DocumentoData), vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '************************************************************************************************************************
        '***************************************** SPED *************************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Importacao": CpoTxt(NCpo) = Importacao: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoNumero": CpoTxt(NCpo) = ImportacaoNumero: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoDrawBack": CpoTxt(NCpo) = ImportacaoDrawBack: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNFE": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A44"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveCte": CpoTxt(NCpo) = ChaveCte: CpoMas(NCpo) = "A44"
        NCpo = NCpo + 1: Cpo(NCpo) = "SituacaoDocFiscal": CpoTxt(NCpo) = SITUACAODOCFISCAL: CpoMas(NCpo) = "##"
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "999######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Round(Icms, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = Round(IcmsDevido, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsEstgems("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsEstgems("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsEstgems("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsEstgems("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TransfSaldoIcms": CpoTxt(NCpo) = TransfSaldoIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = MChrDos(Observacao): CpoMas(NCpo) = "A255"
        If GerarC195 = "X" Then
            NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = ObsFiscal: CpoMas(NCpo) = "A255"
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = MChrDos(ObsFiscal): CpoMas(NCpo) = "A255"
        End If
        NCpo = NCpo + 1: Cpo(NCpo) = "INFComplementar": CpoTxt(NCpo) = MChrDos(INFComplementar): CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ProprioTerceiros": CpoTxt(NCpo) = ProprioTerceiros: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GarePagamento": CpoTxt(NCpo) = GarePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareDocumento": CpoTxt(NCpo) = GareDocumento: CpoMas(NCpo) = "A14"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareAutenticacao": CpoTxt(NCpo) = GareAutenticacao: CpoMas(NCpo) = "A25"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "PisRetFonte": CpoTxt(NCpo) = PisRetFonte: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "CofinsRetFonte": CpoTxt(NCpo) = CofinsRetFonte: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        IncidePisCofins = TblConsEstgems("IncidePisCofins")
        If IncidePisCofins = "S" Then IncidePisCofins = "X" Else IncidePisCofins = ""
        NCpo = NCpo + 1: Cpo(NCpo) = "IncidePisCofins": CpoTxt(NCpo) = IncidePisCofins: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "CodServico": CpoTxt(NCpo) = CodServico: CpoMas(NCpo) = "A10"
        '************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " SUM(CustoNotaTotal)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TipoNota =  " + MSqlStr(TblConsEstgems("TipoNota")) + Chr(13)
        SQL = SQL + " AND   TipoNotaMov =  " + MSqlStr(TblConsEstgems("TipoNotaMov"))
        SQL = SQL + " AND   Data = " + MsqlDat(TblConsEstgems("Data")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) > 0 Then
            PerSegFrete = SegFrete / TblCons(0)
        Else
            PerSegFrete = 0
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        '***************************************** DESCONTOS ********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsDesc (Registro,TipoMovimento,Valor)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + ","
        SQL = SQL + " TRIM(TO_CHAR(TipoMovimentacao,'000'))" + "," + Chr(13)
        SQL = SQL + " Valor" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_RETENCOES" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ITENS ************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsItem (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               Quantidade," + Chr(13)
        SQL = SQL + "               Unitario," + Chr(13)
        SQL = SQL + "               Ipi," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               Desconto," + Chr(13)
        SQL = SQL + "               BaseIpi," + Chr(13)
        SQL = SQL + "               BaseIcms," + Chr(13)
        SQL = SQL + "               ValorIcms," + Chr(13)
        SQL = SQL + "               Reducao," + Chr(13)
        SQL = SQL + "               Custo," + Chr(13)
        SQL = SQL + "               Etiqueta," + Chr(13)
        SQL = SQL + "               Estoque," + Chr(13)
        SQL = SQL + "               DespAces," + Chr(13)
        SQL = SQL + "               DespAcesNT," + Chr(13)
        SQL = SQL + "               Embalagem," + Chr(13)
        SQL = SQL + "               Sequencia," + Chr(13)
        SQL = SQL + "               Total," + Chr(13)
        SQL = SQL + "               DescontoRat," + Chr(13)
        SQL = SQL + "               DescontOper," + Chr(13)
        SQL = SQL + "               PisBase," + Chr(13)
        SQL = SQL + "               Pis," + Chr(13)
        SQL = SQL + "               CofinsBase," + Chr(13)
        SQL = SQL + "               Cofins," + Chr(13)
        SQL = SQL + "               Decreto," + Chr(13)
        SQL = SQL + "               Cfop," + Chr(13)
        SQL = SQL + "               Cst," + Chr(13)
        SQL = SQL + "               BaseSt," + Chr(13)
        SQL = SQL + "               ValorSt," + Chr(13)
        SQL = SQL + "               BaseIcmsSt," + Chr(13)
        SQL = SQL + "               ValorIcmsSt," + Chr(13)
        SQL = SQL + "               CstPis," + Chr(13)
        SQL = SQL + "               CstCofins," + Chr(13)
        SQL = SQL + "               CstIpi," + Chr(13)
        SQL = SQL + "               AliquotaPis," + Chr(13)
        SQL = SQL + "               AliquotaCofins," + Chr(13)
        SQL = SQL + "               ValorSTNaoDestacado," + Chr(13)
        SQL = SQL + "               BaseIcmsStRec," + Chr(13)
        SQL = SQL + "               IcmsStRec," + Chr(13)
        SQL = SQL + "               CatIcmsSt," + Chr(13)
        'DIFAL
        SQL = SQL + "               IcmsDest ," + Chr(13)
        SQL = SQL + "               IcmsRemet ," + Chr(13)
        SQL = SQL + "               FECP ," + Chr(13)
        SQL = SQL + "               FECPST ," + Chr(13)
        'FEM
        SQL = SQL + "               FemBase ," + Chr(13)
        SQL = SQL + "               FemAliquota ," + Chr(13)
        SQL = SQL + "               Fem ," + Chr(13)
        'DESONERAÇÃO
        SQL = SQL + "               IcmsDeson" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                            'PRODUTO
        SQL = SQL + " SUM(V.Quantidade)," + Chr(13)                                                             'QUANTIDADE
        SQL = SQL + "  ROUND(SUM(V.CustoNotaTotal)/SUM(V.Quantidade),4)," + Chr(13)                             'UNITARIO
        SQL = SQL + " SUM(V.Ipi)," + Chr(13)                                                                    'IPI
        SQL = SQL + " MAX(V.Icms)," + Chr(13)                                                                   'ICMS
        SQL = SQL + " SUM(V.CustoNotaTotal) *" + MSqlNum(PerSegFrete) + "," + Chr(13)                           'SEGFRETE
        SQL = SQL + " SUM(V.DescontoItem)," + Chr(13)                                                           'DESCONTO
        SQL = SQL + " SUM(V.BaseIpi)," + Chr(13)                                                                'BASEIPI
        SQL = SQL + " SUM(V.BaseIcms)," + Chr(13)                                                               'BASEICMS
        SQL = SQL + " SUM(V.ValorIcms)," + Chr(13)                                                              'VALORICMS
        SQL = SQL + " MAX(V.Reducao)," + Chr(13)                                                                'REDUCAO
        SQL = SQL + " ROUND(SUM(V.Custo*V.Quantidade)/SUM(V.Quantidade),4)," + Chr(13)                          'CUSTO
        SQL = SQL + " MAX(V.Etiqueta)," + Chr(13)                                                               'ETIQUETA
        SQL = SQL + " MAX(V.Estoque)," + Chr(13)                                                                'ESTOQUE
        SQL = SQL + " SUM(V.DespAces+NVL(V.DespAcesNaoTrib,0))," + Chr(13)                                      'DESPACES
        SQL = SQL + " SUM(NVL(V.DespAcesNaoTrib,0))," + Chr(13)                                                 'DESPACESNT
        SQL = SQL + " SUM(V.Embalagem)/SUM(V.Quantidade)," + Chr(13)                                            'EMBALAGEM
        SQL = SQL + " MAX(V.Sequencia)," + Chr(13)                                                              'SEQUENCIA
        SQL = SQL + " SUM(V.CustoNotaTotal)," + Chr(13)                                                         'TOTAL
        '************************************************************************************************************************
        SQL = SQL + " MAX(V.DescontoRat)," + Chr(13)                                                            'DESCONTORAT
        SQL = SQL + " MAX(V.DescontOper)," + Chr(13)                                                            'DESCONTOPER
        SQL = SQL + " SUM(V.PisBase)," + Chr(13)                                                                'PISBASE
        SQL = SQL + " SUM(V.Pis)," + Chr(13)                                                                    'PIS
        SQL = SQL + " SUM(V.CofinsBase)," + Chr(13)                                                             'COFINSBASE
        SQL = SQL + " SUM(V.Cofins)," + Chr(13)                                                                 'COFINS
        SQL = SQL + " LPad(V.Decreto * 100, 4, '0')" + "," + Chr(13)                                            'DECRETO
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                   'CFOP
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                                'CST
        SQL = SQL + " 0," + Chr(13)                                                                             'BASEST
        SQL = SQL + " 0," + Chr(13)                                                                             'VALORST
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                             'BASEICMSST
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                            'VALORICMSST
        SQL = SQL + " V.CstPis," + Chr(13)                                                                      'CSTPIS
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                   'CSTCOFINS
        SQL = SQL + " V.CstIpi," + Chr(13)                                                                      'CSTIPI
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                     'ALIQUOTAPIS
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                                  'ALIQUOTACOFINS
        SQL = SQL + " SUM(V.ValorSTNaoDestacado)," + Chr(13)                                                    'VALOR ST NAO DESTACADO
        SQL = SQL + " SUM(V.BaseIcmsStRec)," + Chr(13)                                                          'BASEICMSSTREC
        SQL = SQL + " SUM(V.IcmsStRec)," + Chr(13)                                                              'ICMSSTREC
        SQL = SQL + " MAX(V.CatIcmsSt)," + Chr(13)                                                              'CATICMSST
        'DIFAL
        SQL = SQL + " SUM(V.Valor_Icms_Destino)," + Chr(13)                                                     'ICMSDEST
        SQL = SQL + " SUM(V.Valor_Icms_Origem)," + Chr(13)                                                      'ICMSREMET
        SQL = SQL + " SUM(V.Valor_Fcp)," + Chr(13)                                                              'FECP
        SQL = SQL + " SUM(V.FcpSt)," + Chr(13)                                                                  'FECPST
        'FEM
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                             'FEMBASE
        SQL = SQL + " 2," + Chr(13)                                                                             'FEMALIQUOTA
        SQL = SQL + " SUM(V.ValorFem)," + Chr(13)                                                               'FEM
        'DESONERAÇÃO
        SQL = SQL + " SUM(V.IcmsDeson)" + Chr(13)                                                               'ICMSDESON
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + "  V,CadProduto P," + CaminhoSistemaTerceiros + ".LOJA" + Link + "  L" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.Codigo) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   V.TipoNota = " + MSqlStr(TblConsEstgems("TipoNota")) + Chr(13)
        SQL = SQL + " AND   V.TipoNotaMov = " + MSqlStr(TblConsEstgems("TipoNotaMov")) + Chr(13)
        SQL = SQL + " AND   V.Quantidade <> 0" + Chr(13)
        SQL = SQL + " AND   (V.Loja = L.Codigo Or V.Loja = '50'||L.Codigo)" + Chr(13)                                 ' JUNIOR PEDIU PRA MUDAR AQUI
        SQL = SQL + " AND   (L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + Chr(13)
        SQL = SQL + " OR   '50'||L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + ")" + Chr(13)
        SQL = SQL + " AND   V.Data =  " + MsqlDat(TblConsEstgems("Data")) + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo,V.Cfop,V.CstIcms,V.cstpis,V.cstcofins,V.cstipi,V.AliqPis,V.AliqCofins, V.Decreto" + Chr(13)  ' AGRUPAR Processo#00218571
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsItem SET" + Chr(13)
        SQL = SQL + " CstPis = '99'," + Chr(13)
        SQL = SQL + " CstCofins = '99'" + Chr(13)
        SQL = SQL + " WHERE SUBSTR(Cfop,2) IN ('407','556','910','920')" + Chr(13)
        SQL = SQL + " AND Registro IN (SELECT Registro" + Chr(13)
        SQL = SQL + "                  FROM (" + Chr(13)
        SQL = SQL + "                         SELECT Registro,TRIM(MAX(Existe1)||MAX(Existe2)) As Ok" + Chr(13)
        SQL = SQL + "                         FROM (" + Chr(13)
        SQL = SQL + "                                 SELECT Registro," + Chr(13)
        SQL = SQL + "                                 CASE WHEN SUBSTR(Cfop,2) IN ('407','556','910','920') THEN" + Chr(13)
        SQL = SQL + "                                           'O'" + Chr(13)
        SQL = SQL + "                                     ELSE" + Chr(13)
        SQL = SQL + "                                           ' '" + Chr(13)
        SQL = SQL + "                                     END As Existe1," + Chr(13)
        SQL = SQL + "                                 CASE WHEN SUBSTR(Cfop,2) IN ('101','102','403','652','653') THEN" + Chr(13)
        SQL = SQL + "                                           'K'" + Chr(13)
        SQL = SQL + "                                     ELSE" + Chr(13)
        SQL = SQL + "                                           ' '" + Chr(13)
        SQL = SQL + "                                     END As Existe2" + Chr(13)
        SQL = SQL + "                                 FROM EstGemsItem" + Chr(13)
        SQL = SQL + "                                 WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + "                               )" + Chr(13)
        SQL = SQL + "                           GROUP BY Registro" + Chr(13)
        SQL = SQL + "                          )" + Chr(13)
        SQL = SQL + "                    WHERE Ok = 'OK'" + Chr(13)
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SPEDOBS **********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsSpedObs (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               CodAjuste," + Chr(13)
        SQL = SQL + "               CodAjusteApur," + Chr(13)
        SQL = SQL + "               DescrComplementar," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               BaseCalculoIcms," + Chr(13)
        SQL = SQL + "               AliqIcms," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               Outros" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " V.CodAjuste_5_3" + "," + Chr(13)                                                          'CODAJUSTE
        SQL = SQL + " V.CodAjuste_5_1" + "," + Chr(13)                                                          'CODAJUSTEAPURACAO
        SQL = SQL + " V.DescrComplementar" + "," + Chr(13)                                                      'DESCRCOMPLEMENTAR
        SQL = SQL + " NULL AS Codigo," + Chr(13)                                                                'PRODUTO
        SQL = SQL + " V.Vl_Bc_Icms" + "," + Chr(13)                                                             'BASECALCULOICMS
        SQL = SQL + " V.Aliq_Icms" + "," + Chr(13)                                                              'ALIQICMS
        SQL = SQL + " V.Vl_Icms" + "," + Chr(13)                                                                'ICMS
        SQL = SQL + " V.Vl_Outros" + Chr(13)                                                                    'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_C197 " + Link + " V" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FEM **************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsSpedObs (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               CodAjuste," + Chr(13)
        SQL = SQL + "               CodAjusteApur," + Chr(13)
        SQL = SQL + "               DescrComplementar," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               BaseCalculoIcms," + Chr(13)
        SQL = SQL + "               AliqIcms," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               Outros" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                      'REGISTRO
        SQL = SQL + " O.ObsFiscal AS CodAjuste" + "," + Chr(13)                                                  'CODAJUSTE
        SQL = SQL + " '' AS CodAjusteAPur" + "," + Chr(13)                                                       'CODAJUSTEAPURACAO
        SQL = SQL + " I.NomeOperacao" + "," + Chr(13)                                                            'DESCRCOMPLEMENTAR
        SQL = SQL + " P.Codigo" + "," + Chr(13)                                                                  'PRODUTO
        SQL = SQL + " I.BaseIcmsSt" + "," + Chr(13)                                                              'BASECALCULOICMS
        SQL = SQL + " DECODE(I.BaseIcmsSt,0,0,ROUND(I.ValorFem/I.BaseIcmsSt*100,2)) AS AliqIcms" + "," + Chr(13) 'ALIQICMS
        SQL = SQL + " I.ValorFem  AS Icms" + "," + Chr(13)                                                       'ICMS
        SQL = SQL + " 0 AS Outros" + Chr(13)                                                                     'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_FISCAL" + Link + " O," + Chr(13)
        SQL = SQL + "       " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
        SQL = SQL + "       CadProduto P" + Chr(13)
        SQL = SQL + " WHERE O.ChaveRegistro = I.ChaveRegistro" + Chr(13)
        SQL = SQL + " AND   I.Codigo = P.Referencia" + Chr(13)
        SQL = SQL + " AND   O.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SERV *************************************************************************
        '************************************************************************************************************************
        On Error Resume Next
        SQL = " INSERT INTO EstGemsServ (" + Chr(13)
        SQL = SQL + "                             Registro," + Chr(13)
        SQL = SQL + "                             Produto," + Chr(13)
        SQL = SQL + "                             Horas," + Chr(13)
        SQL = SQL + "                             Quantidade," + Chr(13)
        SQL = SQL + "                             Unitario," + Chr(13)
        SQL = SQL + "                             Total," + Chr(13)
        SQL = SQL + "                             Iss," + Chr(13)
        SQL = SQL + "                             Desconto," + Chr(13)
        SQL = SQL + "                             Custo," + Chr(13)
        SQL = SQL + "                             PisBase," + Chr(13)
        SQL = SQL + "                             Pis," + Chr(13)
        SQL = SQL + "                             CofinsBase," + Chr(13)
        SQL = SQL + "                             Cofins," + Chr(13)
        SQL = SQL + "                             Decreto," + Chr(13)
        SQL = SQL + "                             Descricao1," + Chr(13)
        SQL = SQL + "                             Descricao2," + Chr(13)
        SQL = SQL + "                             Descricao3," + Chr(13)
        SQL = SQL + "                             Descricao4" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                            'Produto
        SQL = SQL + " NULL AS Horas," + Chr(13)                                                 'Horas
        SQL = SQL + " SUM(Nvl(V.Quantidade,0))  AS Quantidade," + Chr(13)                       'Quantidade
        SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) / SUM(Nvl(V.Quantidade,0)) AS Unitario," + Chr(13)    'Unitario
        SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) AS Total," + Chr(13)                         'Total
        SQL = SQL + " SUM(Nvl(V.Iss,0))  AS Iss," + Chr(13)                                     'Iss
        SQL = SQL + " SUM(Nvl(V.Desconto,0))  AS Desconto," + Chr(13)                           'Desconto
        SQL = SQL + "  0," + Chr(13)                                                            'Custo
        SQL = SQL + " SUM(Nvl(V.PisBase,0))  AS PisBase," + Chr(13)                             'PisBase
        SQL = SQL + " SUM(Nvl(V.Pis,0))  AS Pis," + Chr(13)                                     'Pis
        SQL = SQL + " SUM(Nvl(V.CofinsBase,0))  AS CofinsBase," + Chr(13)                       'CofinsBase
        SQL = SQL + " SUM(Nvl(V.Cofins,0))  AS Cofins," + Chr(13)                               'Cofins
        SQL = SQL + " '0000'," + Chr(13)                                                        'Decreto
        SQL = SQL + " V.Descricao1 AS Descricao1," + Chr(13)                                    'Descricao1
        SQL = SQL + " NULL AS Descricao2," + Chr(13)                                            'Descricao2
        SQL = SQL + " NULL AS Descricao3," + Chr(13)                                            'Descricao3
        SQL = SQL + " NULL AS Descricao4 " + Chr(13)                                            'Descricao4
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ". VI_SL_ENTRADAS_SERVICO" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.Codigo) = P.Referencia" + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo, V.Descricao1" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 0
        '************************************************************************************************************************
        '***************************************** CIAP *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsCaf (" + Chr(13)
        SQL = SQL + "             Registro," + Chr(13)
        SQL = SQL + "             Produto," + Chr(13)
        SQL = SQL + "             Ciap," + Chr(13)
        SQL = SQL + "             DescricaoCaf, " + Chr(13)
        SQL = SQL + "             ClasseContabil," + Chr(13)
        SQL = SQL + "             CCusto," + Chr(13)
        SQL = SQL + "             CreditoIcms," + Chr(13)
        SQL = SQL + "             CreditoIcmsSt, " + Chr(13)
        SQL = SQL + "             CreditoIcmsCt," + Chr(13)
        SQL = SQL + "             CreditoIcmsDa " + Chr(13)
        SQL = SQL + "             )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)                                                                      'Produto
        SQL = SQL + " DECODE(V.Ciap,'S','X',NULL) AS Ciap," + Chr(13)                                           'Ciap
        SQL = SQL + " V.DescricaoCaf, " + Chr(13)                                                               'Descricao
        SQL = SQL + " TRIM(TO_CHAR(V.ClasseContabil,'00')) AS Classe," + Chr(13)                                'Classe
        SQL = SQL + " '00000' AS CCusto," + Chr(13)                                                             'CCusto
        SQL = SQL + " I.CreditoIcms," + Chr(13)                                                                 'CreditoIcms
        SQL = SQL + " I.CreditoIcmsSt, " + Chr(13)                                                              'CreditoIcmsSt
        SQL = SQL + " I.CreditoIcmsCt," + Chr(13)                                                               'CreditoIcmsCt
        SQL = SQL + " I.CreditoIcmsDa " + Chr(13)                                                               'CreditoIcmsDa
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_CAF" + Link + " V," + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_CAF_FISCAIS" + Link + " I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = I.ChaveRegistro " + Chr(13)
        SQL = SQL + " AND   V.Codigo = I.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo = P.Referencia" + Chr(13)
        SQL = SQL + " AND   NVL(V.ClasseContabil,0) <> 0" + Chr(13)
        SQL = SQL + " AND   V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsPagar (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Ordem," + Chr(13)
        SQL = SQL + " Vencimento," + Chr(13)
        SQL = SQL + " Programacao," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DescontoData," + Chr(13)
        SQL = SQL + " DescontoValor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " PagarOk," + Chr(13)
        SQL = SQL + " Duplicata)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " LPad(SUBSTR(I.NUM_PARC,1,Decode(InStr(I.NUM_PARC,'/'),0,Length(I.NUM_PARC),InStr(I.NUM_PARC,'/')-1)),2,'0')," + Chr(13)  'ORDEM
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'VENCIMENTO
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'PROGRAMACAO
        SQL = SQL + " I.VL_PARC," + Chr(13)                                                                     'VALOR
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'DESCONTODATA
        SQL = SQL + " 0," + Chr(13)                                                                             'DESCONTOVALOR
        SQL = SQL + " " + MSqlStr(Empresa) + "," + Chr(13)                                                      'EMPRESA
        SQL = SQL + " NULL," + Chr(13)                                                                          'PAGAROK
        SQL = SQL + " P.NUM_TIT" + Chr(13)                                                                      'DUPLICATA
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_C140" + Link + " P, " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_C141" + Link + " I" + Chr(13)
        SQL = SQL + " WHERE P.CHAVEREGISTRO = I.CHAVEREGISTRO" + Chr(13)
        SQL = SQL + " AND   P.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro"))
        SQL = SQL + " AND   P.Num_Tit =  " + MSqlStr(TblConsEstgems("NumDoc"))
        SQL = SQL + " AND   I.Num_Tit =  " + MSqlStr(TblConsEstgems("NumDoc"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** CST DE ICMS 500NACIONAL ******************************************************
        '************************************************************************************************************************
        If RegimeApuracao = 0 Then
            SQL = " UPDATE EstGemsItem SET" + Chr(13)
            SQL = SQL + " Cst = '060'" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Cst = '500'"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** EMPRESA SIMPLES NACIONAL *****************************************************
        '************************************************************************************************************************
        If RegimeApuracao = 0 Then
            '********************************************************************************************************************
            '**************  RETIRADO  - DARLAN 07/03/2018 - PROC 224266 ****** SOMENTE CST 300 E 900 ***************************
            '********************************************************************************************************************
            SQL = " UPDATE EstGemsItem SET" + Chr(13)
            SQL = SQL + " CstPis = '99'," + Chr(13)
            SQL = SQL + " CstCofins = '99'," + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " BaseIcmsSt = 0," + Chr(13)
            SQL = SQL + " BaseIcmsStRec = 0," + Chr(13)
            SQL = SQL + " Basest = 0," + Chr(13)
            SQL = SQL + " Icms = 0," + Chr(13)
            SQL = SQL + " IcmsSt = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0," + Chr(13)
            SQL = SQL + " ValorSt = 0," + Chr(13)
            SQL = SQL + " ValorStNaoDestacado = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Cst IN ('000','020','101','102','103','201','202','203')"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " UPDATE EstGems SET" + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** ELIMINANDO VIEW FISCAIS ******************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsFiscais (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " IcmsBase," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " IcmsIsento," + Chr(13)
        SQL = SQL + " IcmsOutras," + Chr(13)
        SQL = SQL + " Cst," + Chr(13)
        SQL = SQL + " ReducaoIcms," + Chr(13)
        SQL = SQL + " IpiBase," + Chr(13)
        SQL = SQL + " IpiIsento," + Chr(13)
        SQL = SQL + " IpiOutras," + Chr(13)
        SQL = SQL + " IpiCredito," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " IpiImposto," + Chr(13)
        SQL = SQL + " IcmsImposto," + Chr(13)
        SQL = SQL + " PisBase," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CofinsBase," + Chr(13)
        SQL = SQL + " Cofins)" + Chr(13)
        SQL = SQL + " SELECT I.Registro                                                      AS Registro," + Chr(13)
        If RegimeApuracao <> "0" Then
            SQL = SQL + "         I.Icms                                                     AS Aliquota," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms)                                            AS IcmsBase," + Chr(13)
            SQL = SQL + "         SUM(NVL(I.ValorIcmsSt,0) +  NVL(I.FecpSt,0))               AS IcmsSt," + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                   FROM LivSTributaria" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                              WHERE Tipo = 'IS'" + Chr(13)
            Else
                SQL = SQL + "                              WHERE TipoSimples = 'IS'" + Chr(13)
            End If
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + "                      AND  SUBSTR(Vi.Cfop,2) Not IN ('556','551')" + Chr(13)
            SQL = SQL + "                     )" + Chr(13)
            SQL = SQL + "              ), 0) + " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi-Vi.BaseIcms - NVL(Vi.DespAcesNT,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "            ), 0) - " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = '020'" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "            ), 0) - " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "            ), 0) AS IcmsIsento," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                  FROM LivSTributaria" + Chr(13)
            SQL = SQL + "                                 WHERE Codigo <> '500'" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                               AND Tipo IN ('OU','ST')" + Chr(13)
            Else
                SQL = SQL + "                               AND TipoSimples IN ('OU','ST')" + Chr(13)
            End If
            SQL = SQL + "                               )" + Chr(13)
            SQL = SQL + "                     OR   SUBSTR(Vi.Cfop,2) IN ('556','551')" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + "              AND    VI.Cst NOT IN ('010','070','370')" + Chr(13)
            SQL = SQL + "            ),0) + " + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.DespAcesNT)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND VI.Cst NOT IN ('010','070','370')" + Chr(13)
            SQL = SQL + "            ),0) + " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total - Vi.BaseIcms - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst IN ('010','070','370')" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) > 0" + Chr(13)
            SQL = SQL + "             ),0) + " + Chr(13)
            SQL = SQL + "         NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.DespAces,0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG ," + Chr(13)
            SQL = SQL + "                     EstGemsItem Vi," + Chr(13)
            SQL = SQL + "                     LivStributaria S" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = S.Codigo" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst <> '060'" + Chr(13)
            SQL = SQL + "                 AND GG.Proprioterceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop,2,3) IN('202','411')" + Chr(13)
            SQL = SQL + "              ),0) + " + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Total,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = '060'" + Chr(13)
            SQL = SQL + "                 AND (Vi.ValorIcmsSt + Vi.ValorStNaoDestacado) = 0" + Chr(13)
            SQL = SQL + "              ),0) AS IcmsOutras," + Chr(13)
            SQL = SQL + "        I.Cst AS Cst," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - Vi.Ipi - Vi.BaseIcms)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "             ), 0) - " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "              FROM  EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = '020'" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "              AND   (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "              ), 0) - " + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "              ), 0) AS ReducaoIcms," + Chr(13)
        Else
            SQL = SQL + "       0 AS Aliquota," + Chr(13)
            SQL = SQL + "       0 AS IcmsBase," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0))) FROM EstGemsItem Vi WHERE Vi.Registro = I.Registro),0) AS IcmsSt," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples = 'IS'),0) AS IcmsIsento,"
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT + Nvl(Vi.DespAces,0)) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples IN('OU','ST')),0) AS IcmsOutras,"
            SQL = SQL + "       I.Cst," + Chr(13)
            SQL = SQL + "       0 AS ReducaoIcms," + Chr(13)
        End If
        SQL = SQL + "        0                                                           AS IpiBase," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiIsento," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiOutras," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ),0)                                                    AS IpiCredito," + Chr(13)
        SQL = SQL + "        G.TipoMovimento                                             AS TipoMovimento," + Chr(13)
        SQL = SQL + "        I.Cfop                                                      AS Cfop," + Chr(13)
        SQL = SQL + "        '0000'                                                      AS Decreto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IpiImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcms)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IcmsImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.PisBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "             ), 0)                                                  AS PisBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Pis)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS Pis," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.CofinsBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS CofinsBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Cofins)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS Cofins" + Chr(13)
        SQL = SQL + " FROM   EstGems G," + Chr(13)
        SQL = SQL + "        EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND    G.Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          I.Registro," + Chr(13)
        SQL = SQL + "          I.Icms," + Chr(13)
        SQL = SQL + "          G.TipoMovimento," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.Cst," + Chr(13)
        SQL = SQL + "          I.Reducao," + Chr(13)
        SQL = SQL + "          G.SituacaoDocFiscal" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
1000
        TblConsEstgems.MoveNext
    Wend
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    GemsAnalise
End Sub
Private Sub EstGemsSequence(ByVal Sequence As String)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
        CriaObjeto (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM Seq_EstGems" + EmpresaBase + " FOR " + Sequence
        CriaObjeto (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function PedidoAnaliseFk() As Boolean
'********************************************************************************************************************************
    If ChkFk.Value = False Then Exit Function
    '****************************************************************************************************************************
    ErroOk = False
    PedidoAnaliseFk = False
    Open PastaLinner + "ANALISE.TXT" For Output As #1
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CFOP PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.Cfop,'NULO') As Cfop" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.Cfop,'X') NOT IN (SELECT Codigo FROM LivCfop)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CFOP INVALIDO"
        Print #1, "-------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CFOP", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("Cfop"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST ICMS PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIcms,'NULO') As CstIcms" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIcms,'X') NOT IN (SELECT Codigo FROM LivSTributaria)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST ICMS INVALIDO"
        Print #1, "------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CSTICMS", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIcms"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST PIS/COFINS PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstPis,'NULO') As CstPis" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstPis,'X') NOT IN (SELECT Codigo FROM LivSTributariaPisCofins)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST PIS/COFINS INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST PIS/COFINS", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstPis"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST IPI PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIpi,'NULO') As CstIpi" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIpi,'X') NOT IN (SELECT Codigo FROM LivSTributariaIpi)" + Chr(13)
     If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
   Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST IPI INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST IPI", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIpi"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ErroOk = True Then
        Arq = PastaLinner + "ANALISE.TXT"
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "Notepad.Exe " + Arq, 1, 1
        Set Chamada = Nothing
    End If
    '****************************************************************************************************************************
End Function
'********************************************************************************************************************************
Private Sub Pedidos()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim RegDenuncia As Boolean
    Dim VerEstProc As Integer
    '****************************************************************************************************************************
    Sistema = "Pedidos"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    If PedidoAnaliseFk = True Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('7') " + Chr(13)
    SQL = SQL + " AND DocumentoEspecie = 'NF' " + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Origem = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND SUBSTR(Historico,1,5) = '(CMV)'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerCmv = TblCons(0)
    Set TblCons = Nothing
    If VerCmv <> 0 Then
        MsgBox "Existem Lançamentos de CMV na Contabilidade para esta Seleção." + Chr(13) + "Terá que ser Excluido para uma nova importação...", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
            SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoComissao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoParcela " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoSpedObs " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedido " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + " AND   DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE NotaInutilizada " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - VENDAPEDIDO
    '****************************************************************************************************************************
    Sequence = UCase("Linner.Seq_VendaPedido" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM VendaPedido " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
        CriaObjeto (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM Seq_VendaPedido" + EmpresaBase + " FOR " + Sequence
        CriaObjeto (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OpIncluirDenuncia.Value = True Or OpSomenteDenuncia.Value = True Then
        RegistroDenuncia = PSqlRegistro("VendaPedido", vEmpDenunciaDes)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + "  VI" + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + " WHERE VI.Empresa = " + MSqlNum(vEmpDenunciaOrigem) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + " WHERE VI.Empresa IN (" + MSqlNum(EmpresaOrigem) + "," + MSqlNum(vEmpDenunciaOrigem) + ")" + Chr(13)
    Else
        SQL = SQL + " WHERE VI.Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    End If
    SQL = SQL + " AND   VI.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " NOT EXISTS (" + Chr(13)
    SQL = SQL + "             SELECT 1 FROM VendaPedido VP" + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + "             WHERE VP.Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + "             WHERE VP.Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
    Else
        SQL = SQL + "             WHERE VP.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    End If
    SQL = SQL + "             AND   VP.DataPedido BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "             AND   VP.RegFiscal = TRIM(TO_CHAR(NVL(Vi.ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           Else
              SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + "  ORDER BY VI.Data,VI.ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        XTermometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendaPedido.EOF)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        RegDenuncia = False
        If OpSomenteDenuncia = True Or OpIncluirDenuncia = True Then
            If PFormat(VinculoEmpresa(PFormat(CStr(TblConsVendaPedido("Empresa")), "####"), "Emp"), "##") = vEmpDenunciaDes Then
                RegDenuncia = True
                RegistroDenuncia = PSqlRegistro("VendaPedido", vEmpDenunciaDes)
            Else
                '****************************************************************************************************************************
                SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
                '****************************************************************************************************************************
            End If
        Else
                '****************************************************************************************************************************
                SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
                '****************************************************************************************************************************
        End If
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        DataPedido = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        DataMovimento = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        If Left(TblConsVendaPedido("Cfop"), 1) < "5" Then
           EntSai = "E"
        Else
           EntSai = "S"
        End If
        'Empresa = PFormat(TblConsVendaPedido("Empresa"), "##")
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsVendaPedido("Empresa")), "####"), "Emp"), "##")
        Condicao = "00"
        Comissao = 0
        EmitidoOk = ""
        BoletoOk = ""
        ChaveNfe = MNull(TblConsVendaPedido("NotaE"))
        Serie = MNull(TblConsVendaPedido("Serie"))
        Nota = TblConsVendaPedido("NumeroNota")
        ContabilCalcular = ""
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("DES") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsVendaPedido("Destino")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox " Cliente não importado: " + MSqlNum(TblConsVendaPedido("Destino")) + "! Importe Dados Cadastrais!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
        Else
            Destinatario = TblCons("Codigo")
        End If
        '************************************************************************************************************************
        Transportador = "00000-0/000"
        Placa = ""
        Frete = "1"
        Associado = "0000"
        DocVinculo = ""
        Prazo = "0"
        Cupom = TblConsVendaPedido("Cupom")
        ChvRegistro = TblConsVendaPedido("ChaveRegistro")
        OutrosDescontos = TblConsVendaPedido("OutrosDescontos")
        SegFrete = TblConsVendaPedido("ValorSeguro") + TblConsVendaPedido("ValorFrete")
        Desconto = TblConsVendaPedido("Desconto")
        DespAces = MVal(TblConsVendaPedido("Despesas")) + MVal(TblConsVendaPedido("AcrescimoValor"))
        Icms = Round(TblConsVendaPedido("ValorIcms"), 2)
        Ipi = TblConsVendaPedido("ValorIpi")
        BaseIpi = TblConsVendaPedido("BaseIpi")
        BaseIcms = TblConsVendaPedido("BaseIcms")
        BaseIcmsSt = TblConsVendaPedido("ValorBaseIcmsSt")
        IcmsSt = TblConsVendaPedido("ValorIcmsSt")
        BaseIcmsDevSt = TblConsVendaPedido("ValorBaseIcmsStDev")
        IcmsDevSt = TblConsVendaPedido("ValorIcmsStDev")
        VrServicos = TblConsVendaPedido("ValorServicos")
        VrIss = TblConsVendaPedido("Iss")
        ValorContabil = TblConsVendaPedido("ValorTotal")
        ValorTotal = TblConsVendaPedido("ValorTotal")
        ValorGlobal = TblConsVendaPedido("ValorMerc")
        TransfSaldoIcms = MVal(PFormat(TblConsVendaPedido("TransfSaldoIcms"), "9999999999#,####"))
        TipoMovimento = TblConsVendaPedido("TipoMovimentacao")
        Cfop = Replace(MNull(TblConsVendaPedido("Cfop")), ".", "")
        UsuarioCadastro = UsuarioOracle
        BloqueioFinal = ""
        GemsOk = ""
        ObservacaoFiscal = ""
        ObservacaoDecreto = ""
        INFComplementar = Left(MNull(TblConsVendaPedido("InfComplementar")), 150)
        '****************************************************************************************************************************
        SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_INF_FISCAL" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(TblConsVendaPedido("ChaveRegistro"))
        Set TblConsVendaPedidoObs = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoObs.EOF) Then
            ObservacaoFiscal = "REF.NF:" + Nota + " " + Serie + "|" + TblConsVendaPedidoObs("Mensagem1") + " " + MNull(TblConsVendaPedidoObs("InfoFiscal"))
        End If
        Set TblConsVendaPedidoObs = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_OBS_FISCAL" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(TblConsVendaPedido("ChaveRegistro"))
        Set TblConsVendaPedidoObs = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoObs.EOF) Then
            'ObservacaoDecreto = "REF.NF:" + Nota + " " + Serie + "|" + TblConsVendaPedidoObs("Mensagem1") + " " + MNull(TblConsVendaPedidoObs("ObsFiscal"))
            ObservacaoDecreto = "REF.NF:" + Nota + " " + Serie + "|" + MNull(TblConsVendaPedidoObs("ObsFiscal"))
        End If
        Set TblConsVendaPedidoObs = Nothing
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        FreteItem = ""
        DescontoItem = ""
        PesoLiquido = 0
        PesoBruto = 0
        Volume = 0
        Numero = 0
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        DataBaseFatura = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        FormaPgto = "00"
        Locais = "00"
        ParcelaCalcular = ""
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblConsVendaPedido("ChaveRegistro")) + "  SituaDocFiscal: " + PFormat(TblConsVendaPedido("SituaDocFiscal"), "##")
        DescricaoComplementar = ""
        DescricaoComplementarOk = ""
        If TblConsVendaPedido("SituaDocFiscal") = 6 Then
            Complemento = "X"
        Else
            Complemento = ""
        End If
        ConferidoOk = "X"
        FaturaOk = "X"
        EstoqueOk = "X"
        ReceberOk = "X"
        DuplicataOk = "X"
        If TblConsVendaPedido("Status") = "C" Then
            CanceladoOk = "X"
        Else
            If TblConsVendaPedido("Status") = "D" Then
                CanceladoOk = "D"
            Else
                CanceladoOk = ""
            End If
        End If
        SITUACAODOCFISCAL = PFormat(TblConsVendaPedido("SituaDocFiscal"), "##")
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        FiscaisCalcular = ""
        RegFiscal = PFormat(TblConsVendaPedido("ChaveRegistro"), "##########")
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        ComissaoCalcular = ""
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        IndPgto = MNull(TblConsVendaPedido("Ind_Pagto"))
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        GnreValor = MNull(TblConsVendaPedido("GnreValor"))
        GnreData = MNull(TblConsVendaPedido("GnreData"))
        GnrePagamento = MNull(TblConsVendaPedido("GnrePagamento"))
        GnreDocumento = MNull(TblConsVendaPedido("GnreDocumento"))
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            If Cfop = "" Then Cfop = "EM BRANCO "
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP: " + Cfop + Chr(13) + "NOTA: " + Nota + " DATA: " + DataPedido, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        
        NCpo = 0
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
            If RegDenuncia = True Then
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = RegistroDenuncia: CpoMas(NCpo) = "########"
            Else
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
            End If
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        End If
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = DataPedido: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = DataMovimento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = EntSai: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = Condicao: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "99#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = EmitidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "BoletoOk": CpoTxt(NCpo) = BoletoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNfe ": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A45"
        NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = Serie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = Nota: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = Destinatario: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = Transportador: CpoMas(NCpo) = "#####-#/###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = Placa: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = Frete: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocVinculo": CpoTxt(NCpo) = DocVinculo: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A20"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDescontos": CpoTxt(NCpo) = OutrosDescontos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsDevSt": CpoTxt(NCpo) = BaseIcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevSt": CpoTxt(NCpo) = IcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrServicos": CpoTxt(NCpo) = VrServicos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrIss": CpoTxt(NCpo) = VrIss: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TransfSaldoIcms": CpoTxt(NCpo) = TransfSaldoIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "BloqueioFinal": CpoTxt(NCpo) = BloqueioFinal: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = MChrDos(ObservacaoFiscal): CpoMas(NCpo) = "A4000"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoDecreto": CpoTxt(NCpo) = Replace(MChrDos(ObservacaoDecreto), "'", ""): CpoMas(NCpo) = "A4000"
        NCpo = NCpo + 1: Cpo(NCpo) = "InfComplementar": CpoTxt(NCpo) = Replace(MChrDos(INFComplementar), "'", ""): CpoMas(NCpo) = "A4000"
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = PesoLiquido: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = PesoBruto: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = Volume: CpoMas(NCpo) = "99999999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = Numero: CpoMas(NCpo) = "999999#"
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseFatura": CpoTxt(NCpo) = DataBaseFatura: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "FormaPgto": CpoTxt(NCpo) = FormaPgto: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ParcelaCalcular": CpoTxt(NCpo) = ParcelaCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementar": CpoTxt(NCpo) = DescricaoComplementar: CpoMas(NCpo) = "A2048"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementarOk": CpoTxt(NCpo) = DescricaoComplementarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = Complemento: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FaturaOk": CpoTxt(NCpo) = FaturaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DuplicataOk": CpoTxt(NCpo) = DuplicataOk: CpoMas(NCpo) = "A1"
'        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CANCELADOOK: CpoMas(NCpo) = "999999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CanceladoOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "##########"
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ComissaoCalcular": CpoTxt(NCpo) = ComissaoCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "SituacaoDocFiscal": CpoTxt(NCpo) = SITUACAODOCFISCAL: CpoMas(NCpo) = "##"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Cupom": CpoTxt(NCpo) = Cupom: CpoMas(NCpo) = "99999#"
        '****************************************************************************************************************************
        IncidePisCofins = TblConsVendaPedido("IncidePisCofins")
        If IncidePisCofins = "S" Then IncidePisCofins = "X" Else IncidePisCofins = ""
        NCpo = NCpo + 1: Cpo(NCpo) = "IncidePisCofins": CpoTxt(NCpo) = IncidePisCofins: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnrePagamento": CpoTxt(NCpo) = GnrePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreDocumento": CpoTxt(NCpo) = GnreDocumento: CpoMas(NCpo) = "A14"
        '****************************************************************************************************************************
        SQL = "INSERT INTO VendaPedido(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '*********************************************** FISCAIS ********************************************************************
        '****************************************************************************************************************************
        If MNull(CanceladoOk) = "" Then
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaPedidoFiscais (" + Chr(13)
            SQL = SQL + "                     Registro," + Chr(13)
            SQL = SQL + "                     Aliquota," + Chr(13)
            SQL = SQL + "                     Cst," + Chr(13)
            SQL = SQL + "                     IcmsBase," + Chr(13)
            SQL = SQL + "                     ReducaoIcms," + Chr(13)
            SQL = SQL + "                     IcmsSt," + Chr(13)
            SQL = SQL + "                     IcmsIsento," + Chr(13)
            SQL = SQL + "                     IcmsOutras," + Chr(13)
            SQL = SQL + "                     IpiBase," + Chr(13)
            SQL = SQL + "                     IpiIsento," + Chr(13)
            SQL = SQL + "                     IpiOutras," + Chr(13)
            SQL = SQL + "                     IpiCredito," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     Cfop," + Chr(13)
            SQL = SQL + "                     Decreto," + Chr(13)
            SQL = SQL + "                     IcmsImposto," + Chr(13)
            SQL = SQL + "                     IpiImposto," + Chr(13)
            SQL = SQL + "                     PisBase," + Chr(13)
            SQL = SQL + "                     Pis," + Chr(13)
            SQL = SQL + "                     CofinsBase," + Chr(13)
            SQL = SQL + "                     Cofins" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                   SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                   SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + "  NVL(Aliquota,0)," + Chr(13)
            SQL = SQL + "  NVL(CstIcms,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsBase,0)," + Chr(13)
            SQL = SQL + "  NVL(ValorReducao,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsSt,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsOutras,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiBase,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiOutras,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiCredito,0)," + Chr(13)
            SQL = SQL + " TRIM(TO_CHAR(TipoMovimentacao,'000'))," + Chr(13)
            
            
            
            SQL = SQL + " REPLACE(Cfop,'.','')," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + "  ROUND(NVL(IcmsImposto,0),2)," + Chr(13)
            SQL = SQL + "  NVL(IpiCredito,0)," + Chr(13)
            SQL = SQL + "  NVL(PisBase,0)," + Chr(13)
            SQL = SQL + "  NVL(Pis,0)," + Chr(13)
            SQL = SQL + "  NVL(CofinsBase,0)," + Chr(13)
            SQL = SQL + "  NVL(Cofins,0)" + Chr(13)
            SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_FISCAIS" + Link + Chr(13)
            SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   Emissao = " + MsqlDat(TblConsVendaPedido("Data")) + Chr(13)
            'SQL = SQL + " AND ChaveRegistro = 62423"
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaPedidoFiscais (" + Chr(13)
            SQL = SQL + "                     Registro," + Chr(13)
            SQL = SQL + "                     Aliquota," + Chr(13)
            SQL = SQL + "                     Cst," + Chr(13)
            SQL = SQL + "                     IcmsBase," + Chr(13)
            SQL = SQL + "                     IcmsSt," + Chr(13)
            SQL = SQL + "                     IcmsIsento," + Chr(13)
            SQL = SQL + "                     IcmsOutras," + Chr(13)
            SQL = SQL + "                     IpiBase," + Chr(13)
            SQL = SQL + "                     IpiIsento," + Chr(13)
            SQL = SQL + "                     IpiOutras," + Chr(13)
            SQL = SQL + "                     IpiCredito," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     Cfop," + Chr(13)
            SQL = SQL + "                     Decreto," + Chr(13)
            SQL = SQL + "                     IcmsImposto," + Chr(13)
            SQL = SQL + "                     IpiImposto," + Chr(13)
            SQL = SQL + "                     PisBase," + Chr(13)
            SQL = SQL + "                     Pis," + Chr(13)
            SQL = SQL + "                     CofinsBase," + Chr(13)
            SQL = SQL + "                     Cofins" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                    SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  000," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TipoMovimento, "###")) + "," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0" + Chr(13)
            SQL = SQL + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        '*********************************************** SPEDOBS ********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoSpedObs (" + Chr(13)
        SQL = SQL + "                     Registro," + Chr(13)
        SQL = SQL + "                     CodAjuste," + Chr(13)
        SQL = SQL + "                     CodAjusteApur," + Chr(13)
        SQL = SQL + "                     DescrComplementar," + Chr(13)
        SQL = SQL + "                     Produto," + Chr(13)
        SQL = SQL + "                     BaseCalculoIcms," + Chr(13)
        SQL = SQL + "                     AliqIcms," + Chr(13)
        SQL = SQL + "                     Icms," + Chr(13)
        SQL = SQL + "                     Outros" + Chr(13)
        SQL = SQL + "                    )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " V.CodAjuste_5_3" + "," + Chr(13)                                                          'CODAJUSTE
        SQL = SQL + " V.CodAjuste_5_1" + "," + Chr(13)                                                          'CODAJUSTEAPURACAO
        SQL = SQL + " V.DescrComplementar" + "," + Chr(13)                                                      'DESCRCOMPLEMENTAR
        SQL = SQL + " NULL AS Codigo," + Chr(13)                                                                'PRODUTO
        SQL = SQL + " V.Vl_Bc_Icms" + "," + Chr(13)                                                             'BASECALCULOICMS
        SQL = SQL + " V.Aliq_Icms" + "," + Chr(13)                                                              'ALIQICMS
        SQL = SQL + " V.Vl_Icms" + "," + Chr(13)                                                                'ICMS
        SQL = SQL + " V.Vl_Outros" + Chr(13)                                                                    'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_OBS_C197 " + Link + " V" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '*********************************************** ITEM ***********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoItem (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  Produto," + Chr(13)
        SQL = SQL + "                  Quantidade," + Chr(13)
        SQL = SQL + "                  Unitario," + Chr(13)
        SQL = SQL + "                  Ipi," + Chr(13)
        SQL = SQL + "                  Icms," + Chr(13)
        SQL = SQL + "                  SegFrete," + Chr(13)
        SQL = SQL + "                  Desconto," + Chr(13)
        SQL = SQL + "                  BaseIpi," + Chr(13)
        SQL = SQL + "                  BaseIcms," + Chr(13)
        SQL = SQL + "                  ValorIcms," + Chr(13)
        SQL = SQL + "                  Reducao," + Chr(13)
        SQL = SQL + "                  Volume," + Chr(13)
        SQL = SQL + "                  Custo," + Chr(13)
        SQL = SQL + "                  Pedido," + Chr(13)
        SQL = SQL + "                  Nome," + Chr(13)
        SQL = SQL + "                  Unidade," + Chr(13)
        SQL = SQL + "                  Total," + Chr(13)
        SQL = SQL + "                  ValorGlobal," + Chr(13)
        SQL = SQL + "                  PisBase," + Chr(13)
        SQL = SQL + "                  Pis," + Chr(13)
        SQL = SQL + "                  CofinsBase," + Chr(13)
        SQL = SQL + "                  Cofins," + Chr(13)
        SQL = SQL + "                  Decreto," + Chr(13)
        SQL = SQL + "                  ValorIpi," + Chr(13)
        SQL = SQL + "                  CodOficial," + Chr(13)
        SQL = SQL + "                  Cfop," + Chr(13)
        SQL = SQL + "                  Cst," + Chr(13)
        SQL = SQL + "                  BaseSt," + Chr(13)
        SQL = SQL + "                  ValorSt," + Chr(13)
        SQL = SQL + "                  BaseIcmsSt," + Chr(13)
        SQL = SQL + "                  ValorIcmsSt," + Chr(13)
        SQL = SQL + "                  CstPis," + Chr(13)
        SQL = SQL + "                  CstCofins," + Chr(13)
        SQL = SQL + "                  CsTipi," + Chr(13)
        SQL = SQL + "                  AliquotaPis," + Chr(13)
        SQL = SQL + "                  AliquotaCofins," + Chr(13)
        SQL = SQL + "                  ValorIcms_St ," + Chr(13)
        SQL = SQL + "                  Valor_IPI ," + Chr(13)
       'DIFAL
        SQL = SQL + "                  IcmsDest ," + Chr(13)
        SQL = SQL + "                  IcmsRemet ," + Chr(13)
        SQL = SQL + "                  FECP " + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
           If RegDenuncia = True Then
              SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)                                    'Registro
            Else
              SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
             End If
         Else
             SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
         End If
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                         'Produto
        SQL = SQL + " NVL(SUM(V.QtdEmb),0)  AS Quantidade," + Chr(13)                                        'Quantidade
        SQL = SQL + " NVL(SUM(V.Quantidade * Unitario) / SUM(DECODE(V.QtdEmb,0,1,V.QtdEmb)),0) AS Unitario," + Chr(13) 'Unitario
        SQL = SQL + " NVL(MAX(V.Ipi),0)  AS Ipi," + Chr(13)                                                  'Ipi
        SQL = SQL + " NVL(MAX(V.Icms),0)  AS Icms," + Chr(13)                                                'Icms
       'SQL = SQL + " Sum(NVL(V.CustoNotaTotal,0) + NVL(V.Desconto,0) - NVL(V.Total,0))  AS SegFrete," + Chr(13)   'SegFrete
        SQL = SQL + " Sum(NVL(SegFrete,0))  AS SegFrete," + Chr(13)                                          'SegFrete
        SQL = SQL + " NVL(SUM(V.Desconto),0)  AS Desconto," + Chr(13)                                        'Desconto
        SQL = SQL + " NVL(SUM(V.BaseIpi),0)  AS BaseIpi," + Chr(13)                                          'BaseIpi
        SQL = SQL + " NVL(SUM(V.BaseIcms),0)  AS BaseIcms," + Chr(13)                                        'BaseIcms
        SQL = SQL + " ROUND(NVL(SUM(V.ValorIcms),0),2)  AS ValorIcms," + Chr(13)                             'ValorIcms
        SQL = SQL + " NVL(SUM(V.Reducao),0)  AS Reducao," + Chr(13)                                          'Reducao
        SQL = SQL + " NVL(SUM(V.Volume),0)  AS Volume," + Chr(13)                                            'Volume
        SQL = SQL + " NVL(SUM(V.Custo),0)  AS Custo," + Chr(13)                                              'Custo
        SQL = SQL + " NVL(MAX(V.Pedido),0)  AS Pedido," + Chr(13)                                            'Pedido
        SQL = SQL + " SUBSTR(MAX(V.Nome),1,40) AS Nome," + Chr(13)                                           'Nome
        SQL = SQL + " MAX(V.Unidade)  AS Unidade," + Chr(13)                                                 'Unidade
        SQL = SQL + " NVL(SUM(V.CustoNotaTotal),0)  AS Total," + Chr(13)                                     'Total
        SQL = SQL + " NVL(SUM(V.ValorMerc),0)  AS Total," + Chr(13)                                          'ValorGlobal
        SQL = SQL + " NVL(SUM(V.PisBase),0)  AS PisBase," + Chr(13)                                          'PisBase
        SQL = SQL + " NVL(SUM(V.Pis),0)  AS Pis," + Chr(13)                                                  'Pis
        SQL = SQL + " NVL(SUM(V.CofinsBase),0)  AS CofinsBase," + Chr(13)                                    'CofinsBase
        SQL = SQL + " NVL(SUM(V.Cofins),0)  AS Cofins," + Chr(13)                                            'Cofins
        SQL = SQL + " NVL(MAX(V.Decreto),0)  AS Decreto," + Chr(13)                                          'Decreto
        SQL = SQL + " NVL(SUM(V.ValorIpi),0)  AS ValorIpi," + Chr(13)                                        'ValorIpi
        SQL = SQL + " P.Codigo," + Chr(13)                                                                   'CodOficial
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                'Cfop
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                             'Cst
        SQL = SQL + " NVL(SUM(V.BaseSt),0)  AS BaseSt," + Chr(13)                                            'BaseSt
        SQL = SQL + " NVL(SUM(V.ValorSt),0)  AS ValorSt," + Chr(13)                                          'ValorSt
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                          'BaseIcmsSt
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                         'ValorIcmsSt
        SQL = SQL + " V.CstPis," + Chr(13)                                                                   'CstPis
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                'CstCofins
        SQL = SQL + " V.CsTipi," + Chr(13)                                                                   'CsTipi
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                  'AliquotaPis
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                               'AliquotaCofins
        SQL = SQL + " V.ValorIcms_St," + Chr(13)                                                             'ValorIcms_St
        SQL = SQL + " V.Valor_IPI," + Chr(13)                                                                'Valor_IPI
       'DIFAL
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Icms_Destino),0),2) ," + Chr(13)                                 'IcmsDest
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Icms_Origem),0),2) ," + Chr(13)                                  'IcmsRemet
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Fcp),0),2) " + Chr(13)                                           'Fecp
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedIdo_Produtos" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        RegErro = RegFiscal
        SQL = SQL + " AND   TO_CHAR(V.Codigo) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   Emissao = " + MsqlDat(TblConsVendaPedido("Data")) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
           If RegDenuncia = True Then
              SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
           Else
              SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
           End If
       Else
           SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
       End If
       SQL = SQL + "  P.Codigo,V.Cfop, V.CstIcms,V.CstPis,V.CstCofins,V.CsTipi,V.AliqPis,V.AliqCofins,V.ValorIcms_St, V.Valor_IPI"
       AbreTabela.SqlSELECT (SQL)
       '****************************************************************************************************************************
       '*********************************************** SERV ***********************************************************************
       '****************************************************************************************************************************
            On Error Resume Next
            SQL = " INSERT INTO VendaPedidoServ (" + Chr(13)
            SQL = SQL + "                             Registro,  " + Chr(13)
            SQL = SQL + "                             Produto," + Chr(13)
            SQL = SQL + "                             Horas," + Chr(13)
            SQL = SQL + "                             Quantidade," + Chr(13)
            SQL = SQL + "                             Unitario," + Chr(13)
            SQL = SQL + "                             Total," + Chr(13)
            SQL = SQL + "                             Iss," + Chr(13)
            SQL = SQL + "                             Desconto," + Chr(13)
            SQL = SQL + "                             Custo," + Chr(13)
            SQL = SQL + "                             PisBase," + Chr(13)
            SQL = SQL + "                             Pis," + Chr(13)
            SQL = SQL + "                             CofinsBase," + Chr(13)
            SQL = SQL + "                             Cofins," + Chr(13)
            SQL = SQL + "                             Decreto," + Chr(13)
            SQL = SQL + "                             Descricao1," + Chr(13)
            SQL = SQL + "                             Descricao2," + Chr(13)
            SQL = SQL + "                             Descricao3," + Chr(13)
            SQL = SQL + "                             Descricao4" + Chr(13)
            SQL = SQL + "                       )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                    SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                            'Produto
            SQL = SQL + " NULL AS Horas," + Chr(13)                                                 'Horas
            SQL = SQL + " SUM(Nvl(V.Quantidade,0))  AS Quantidade," + Chr(13)                       'Quantidade
            SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) / SUM(Nvl(V.Quantidade,0))  AS Unitario," + Chr(13)   'Unitario
            SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) AS Total," + Chr(13)                         'Total
            SQL = SQL + " SUM(Nvl(V.Iss,0))  AS Iss," + Chr(13)                                     'Iss
            SQL = SQL + " SUM(Nvl(V.Desconto,0))  AS Desconto," + Chr(13)                           'Desconto
            SQL = SQL + "  0," + Chr(13)                                                            'Custo
            SQL = SQL + " SUM(Nvl(V.PisBase,0))  AS PisBase," + Chr(13)                             'PisBase
            SQL = SQL + " SUM(Nvl(V.Pis,0))  AS Pis," + Chr(13)                                     'Pis
            SQL = SQL + " SUM(Nvl(V.CofinsBase,0))  AS CofinsBase," + Chr(13)                       'CofinsBase
            SQL = SQL + " SUM(Nvl(V.Cofins,0))  AS Cofins," + Chr(13)                               'Cofins
            SQL = SQL + " '0000'," + Chr(13)                                                        'Decreto
            SQL = SQL + " V.Descricao1 AS Descricao1," + Chr(13)                                    'Descricao1
            SQL = SQL + " NULL AS Descricao2," + Chr(13)                                            'Descricao2
            SQL = SQL + " NULL AS Descricao3," + Chr(13)                                            'Descricao3
            SQL = SQL + " NULL AS Descricao4 " + Chr(13)                                            'Descricao4
            SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedIdo_SerVico" + Link + "  V, CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   TO_CHAR(V.Codigo) = P.Referencia" + Chr(13)
            SQL = SQL + " GROUP BY P.Codigo, V.Descricao1" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            On Error GoTo 0
       '****************************************************************************************************************************
       
        '****************************************************************************************************************************
        '*********************************************** PARCELA ********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoParcela (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Ordem," + Chr(13)
        SQL = SQL + " Vencimento," + Chr(13)
        SQL = SQL + " Programacao," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DescontoData," + Chr(13)
        SQL = SQL + " DescontoValor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Boleto," + Chr(13)
        SQL = SQL + " Duplicata," + Chr(13)
        SQL = SQL + " ReceberOk," + Chr(13)
        SQL = SQL + " Extenso1," + Chr(13)
        SQL = SQL + " Extenso2," + Chr(13)
        SQL = SQL + " Extenso3," + Chr(13)
        SQL = SQL + " Local)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
            If RegDenuncia = True Then
                SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)                                     'Registro
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
        Else
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        End If
        SQL = SQL + " Trim(To_Char(I.NUM_PARC,'00'))," + Chr(13)                                                'Ordem
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'Vencimento
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'Programacao
        SQL = SQL + " I.VL_PARC," + Chr(13)                                                                     'Valor
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'DescontoData
        SQL = SQL + " 0," + Chr(13)                                                                             'DescontoValor
        SQL = SQL + " " + MSqlStr(Empresa) + "," + Chr(13)                                                      'Empresa
        SQL = SQL + " NULL," + Chr(13)                                                                          'BoletoROK
        SQL = SQL + " P.NUM_TIT," + Chr(13)                                                                     'Duplicata
        SQL = SQL + " NULL," + Chr(13)                                                                          'ReceberOk
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso1
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso2
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso3
        SQL = SQL + " '01'" + Chr(13)                                                                           'Local
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_C140" + Link + " P, " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_C141" + Link + " I" + Chr(13)
        SQL = SQL + " WHERE P.CHAVEREGISTRO = I.CHAVEREGISTRO" + Chr(13)
        SQL = SQL + " AND   P.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '******************************************** EMPRESA SIMPLES NACIONAL ******************************************************
        '****************************************************************************************************************************
        ' FEITO NO LINNER POIS NO SUPERUS NÃO TINHA CONDIÇÕES DE FAZER - DARLAN 13/04/2017
        '****************************************************************************************************************************
        If RegApur = 0 And SimplesCst090 <> "" Then
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedidoItem SET" + Chr(13)
            SQL = SQL + " Icms = 0," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0," + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Icms <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedido SET" + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedidoFiscais SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsBase," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " IcmsBase = 0," + Chr(13)
            SQL = SQL + " IcmsImposto = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
1000
        TblConsVendaPedido.MoveNext
    Wend
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
    '*************************************************NUMERAÇÃO DAS NOTAS INUTILIZADAS ******************************************
    '****************************************************************************************************************************
991
    SQL = " INSERT INTO" + Chr(13)
    SQL = SQL + " NotaInutilizada (" + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " Serie," + Chr(13)
    SQL = SQL + " Nota)" + Chr(13)
    SQL = SQL + " SELECT TRIM(TO_CHAR(Loja, '00')) AS Loja, " + Chr(13)
    SQL = SQL + "        Data, " + Chr(13)
    SQL = SQL + "        Serie, " + Chr(13)
    SQL = SQL + "        NumeroNota " + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_INUTILIZA" + Link + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Loja = " + MSqlNum(EmpresaBase) + Chr(13)
    SQL = SQL + " AND NumeroNota NOT IN (SELECT Nota FROM NotaInutilizada" + Chr(13)
    SQL = SQL + "                        WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                        AND Data BETWEEN " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Ecfs()
    '****************************************************************************************************************************
    Dim CpoTxt(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim Cpo(99) As Variant
    Dim CpoOk As Boolean
    Dim VerEstProc As Integer
    '****************************************************************************************************************************
    Sistema = "Ecfs"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('7','8')" + Chr(13)
    SQL = SQL + " AND DocumentoEspecie = 'MR'" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Origem = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND SUBSTR(Historico,1,5) = '(CMV)'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerCmv = TblCons(0)
    Set TblCons = Nothing
    If VerCmv <> 0 Then
        MsgBox "Existem Lançamentos de CMV na Contabilidade para esta Seleção." + Chr(13) + "Terá que ser Excluido para uma nova importação...", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfDist " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfProd " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
         If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                   SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                   SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
         End If
         '***********************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupom " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupomItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupomNfce " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
           SQL = SQL + " AND (" + Chr(13)
           For A = 0 To ListaChave.ListCount - 1
               If A = 0 Then
                  SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               Else
                  SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
               End If
           Next A
           SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                   SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                   SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - VENDAECF
    '****************************************************************************************************************************
    Sequence = UCase("Linner.Seq_VendaEcf" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
        CriaObjeto (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM Seq_VendaEcf" + EmpresaBase + " FOR " + Sequence
        CriaObjeto (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '************************************************ ELIMINACAO DA VI_SL_VENDASECF *********************************************
    '******************************************** ELIMINACAO DA VI_SL_VENDASECF_FISCAIS *****************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".VendaEcfRegTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".VendaEcfRegTmp AS " + Chr(13)
    SQL = SQL + " SELECT DISTINCT V.ChaveRegistro" + Chr(13)
    SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".VI_SL_VendasEcf_Produtos" + Link + "  V , VinculoEmpresa E" + Chr(13)
    SQL = SQL + " WHERE V.Loja = E.Loja" + Chr(13)
    SQL = SQL + " AND   V.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
    SQL = SQL + " AND   V.Situacao <> 'C'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT ChaveRegistro" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".VendaEcfRegTmp" + Chr(13)
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           Else
              SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    SQL = SQL + " ORDER BY ChaveRegistro"
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = PSqlCount(SQL)
    XTermometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsChRg = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsChRg.EOF) Then
        TblConsChRg.MoveFirst
        While Not (TblConsChRg.EOF)
            '********************************************************************************************************************
             XTermometro.Value = XTermometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
            Set TblEstGems = AbreTabela.SqlSELECT(SQL)
            Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
            Set TblEstGems = Nothing
            '********************************************************************************************************************
            SQL = " DELETE  VendaEcfCupomItemTmp "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaEcfCupomItemTmp (" + Chr(13)
            SQL = SQL + "                       Registro , " + Chr(13)
            SQL = SQL + "                       ChaveRegistro , " + Chr(13)
            SQL = SQL + "                       Empresa , " + Chr(13)
            SQL = SQL + "                       Data , " + Chr(13)
            SQL = SQL + "                       Ecf , " + Chr(13)
            SQL = SQL + "                       Cupom , " + Chr(13)
            SQL = SQL + "                       Sequencia , " + Chr(13)
            SQL = SQL + "                       Produto , " + Chr(13)
            SQL = SQL + "                       Quantidade , " + Chr(13)
            SQL = SQL + "                       QuantCancel , " + Chr(13)
            SQL = SQL + "                       Unidade , " + Chr(13)
            SQL = SQL + "                       Total , " + Chr(13)
            SQL = SQL + "                       Acrescimo , " + Chr(13)
            SQL = SQL + "                       Desconto , " + Chr(13)
            SQL = SQL + "                       Cancelados , " + Chr(13)
            SQL = SQL + "                       Aliquota , " + Chr(13)
            SQL = SQL + "                       ValorIcms , " + Chr(13)
            SQL = SQL + "                       Cst , " + Chr(13)
            SQL = SQL + "                       Cfop , " + Chr(13)
            SQL = SQL + "                       CstPis , " + Chr(13)
            SQL = SQL + "                       CstCofins , " + Chr(13)
            SQL = SQL + "                       PisBase , " + Chr(13)
            SQL = SQL + "                       Pis , " + Chr(13)
            SQL = SQL + "                       CofinsBase , " + Chr(13)
            SQL = SQL + "                       Cofins , " + Chr(13)
            SQL = SQL + "                       AliquotaPis , " + Chr(13)
            SQL = SQL + "                       AliquotaCofins , " + Chr(13)
            SQL = SQL + "                       Serie , " + Chr(13)
            SQL = SQL + "                       Chave_Acesso , " + Chr(13)
            SQL = SQL + "                       Tanque , " + Chr(13)
            SQL = SQL + "                       Bico , " + Chr(13)
            SQL = SQL + "                       Situacao , " + Chr(13)
            SQL = SQL + "                       CnpjCpf , " + Chr(13)
            SQL = SQL + "                       Numero_Cfe , " + Chr(13)
            SQL = SQL + "                       Aliquota_Fcp , " + Chr(13)
            SQL = SQL + "                       Valor_Fcp" + Chr(13)
            SQL = SQL + "                      )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + " AS Registro , " + Chr(13)
            SQL = SQL + "  V.ChaveRegistro , " + Chr(13)
            SQL = SQL + "  E.Codigo AS Empresa," + Chr(13)
            SQL = SQL + "  V.Data," + Chr(13)
            SQL = SQL + "  V.Ecf," + Chr(13)
            SQL = SQL + " LPAD (V.Numero_Cfe , 6 , '0')As Cupom , " + Chr(13)
            SQL = SQL + " TRIM (TO_CHAR (V.Sequencia , '0000')), " + Chr(13)
            SQL = SQL + " DECODE (V.Codigo , 9999999 , '00000-0' , P.Codigo)As Produto , " + Chr(13)
            SQL = SQL + " V.Quantidade , " + Chr(13)
            SQL = SQL + " V.QtdE_Cancelado" + " , " + Chr(13)
            SQL = SQL + " V.Embalagem , " + Chr(13)
            SQL = SQL + " V.Total , " + Chr(13)
            SQL = SQL + " V.Acrescimo , " + Chr(13)
            SQL = SQL + " V.Desconto , " + Chr(13)
            SQL = SQL + " V.Cancelamento , " + Chr(13)
            SQL = SQL + " V.Icms , " + Chr(13)
            SQL = SQL + " V.ValorIcms , " + Chr(13)
            SQL = SQL + " V.CstIcms , " + Chr(13)
            SQL = SQL + " V.Cfop , " + Chr(13)
            SQL = SQL + " V.CstPis , " + Chr(13)
            SQL = SQL + " V.CstCofins , " + Chr(13)
            SQL = SQL + " V.PisBase , " + Chr(13)
            SQL = SQL + " V.Pis , " + Chr(13)
            SQL = SQL + " V.CofinsBase , " + Chr(13)
            SQL = SQL + " V.Cofins , " + Chr(13)
            SQL = SQL + " V.AliqPis , " + Chr(13)
            SQL = SQL + " V.AliqCofins , " + Chr(13)
            SQL = SQL + " SUBSTR (LPAD (REPLACE (V.Numero_Serie , '-' , ''), 20 , '0'), 12 , 9), " + Chr(13)
            SQL = SQL + " V.Chave_Acesso , " + Chr(13)
            SQL = SQL + " DECODE (V.Tanque , NULL , NULL , LPAD (V.Tanque , 2 , '0')), " + Chr(13)
            SQL = SQL + " DECODE (V.Bico , NULL , NULL , LPAD (V.Bico , 2 , '0')), " + Chr(13)
            SQL = SQL + " V.Aliquota_Fcp , " + Chr(13)
            SQL = SQL + " DECODE (V.Situacao  , 'P' , '00' , DECODE (V.Situacao  , 'C' , '02' , V.Situacao )), " + Chr(13)
            SQL = SQL + " SUBSTR(V.CnpjCpf,1,14) , " + Chr(13)
            SQL = SQL + " V.Numero_Cfe , " + Chr(13)
            SQL = SQL + " V.Valor_Fcp" + Chr(13)
            SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".VI_SL_VendasEcf_Produtos" + Link + "  V , CadProduto P , VinculoEmpresa E" + Chr(13)
            SQL = SQL + " WHERE V.Loja = E.Loja" + Chr(13)
            SQL = SQL + " AND   V.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
            SQL = SQL + " AND   TO_CHAR (V.Codigo)= P.Referencia" + Chr(13)
            SQL = SQL + " AND   V.Situacao <> 'C'" + Chr(13)
            SQL = SQL + " AND   V.ChaveRegistro = " + MSqlNum(TblConsChRg("ChaveRegistro"))
            '********************************************************************************************************************
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '******************************************* VENDAECF ***************************************************************
            '********************************************************************************************************************
            SQL = " INSERT INTO VendaEcf (" + Chr(13)
            SQL = SQL + " Registro , " + Chr(13)
            SQL = SQL + " Empresa , " + Chr(13)
            SQL = SQL + " Data , " + Chr(13)
            SQL = SQL + " TipoMovimento , " + Chr(13)
            SQL = SQL + " Cfop , " + Chr(13)
            SQL = SQL + " Ecf , " + Chr(13)
            SQL = SQL + " Desconto , " + Chr(13)
            SQL = SQL + " ValorContabil , " + Chr(13)
            SQL = SQL + " ValorTotal , " + Chr(13)
            SQL = SQL + " Observacao , " + Chr(13)
            SQL = SQL + " Icms , " + Chr(13)
            SQL = SQL + " BaseIcms , " + Chr(13)
            SQL = SQL + " EstoqueOk , " + Chr(13)
            SQL = SQL + " CanceladoOk , " + Chr(13)
            SQL = SQL + " UsuarioCadastro , " + Chr(13)
            SQL = SQL + " IcmsSt , " + Chr(13)
            SQL = SQL + " BaseIcmsSt , " + Chr(13)
            SQL = SQL + " RegFiscal , " + Chr(13)
            SQL = SQL + " ConferidoOk , " + Chr(13)
            SQL = SQL + " Cancelado , " + Chr(13)
            SQL = SQL + " Inicial , " + Chr(13)
            SQL = SQL + " Final , " + Chr(13)
            SQL = SQL + " BloqueioFinal , " + Chr(13)
            SQL = SQL + " RegContabil , " + Chr(13)
            SQL = SQL + " GemsOk , " + Chr(13)
            SQL = SQL + " GerencialOk , " + Chr(13)
            SQL = SQL + " Comissao , " + Chr(13)
            SQL = SQL + " ValorGlobal , " + Chr(13)
            SQL = SQL + " Associado , " + Chr(13)
            SQL = SQL + " GemsGerencialOk , " + Chr(13)
            SQL = SQL + " DescontoRateio , " + Chr(13)
            SQL = SQL + " Contador , " + Chr(13)
            SQL = SQL + " ContadorZ , " + Chr(13)
            SQL = SQL + " ContadorOrdem , " + Chr(13)
            SQL = SQL + " GtFinal , " + Chr(13)
            SQL = SQL + " VendaBruta , " + Chr(13)
            SQL = SQL + " BasePis , " + Chr(13)
            SQL = SQL + " ValorPis , " + Chr(13)
            SQL = SQL + " BaseCofins , " + Chr(13)
            SQL = SQL + " ValorCofins , " + Chr(13)
            SQL = SQL + " PisRetfonte , " + Chr(13)
            SQL = SQL + " CofinsRetfonte , " + Chr(13)
            SQL = SQL + " Iss)" + Chr(13)
            SQL = SQL + " SELECT Registro , " + Chr(13)
            SQL = SQL + "        Empresa , " + Chr(13)
            SQL = SQL + "        Data , " + Chr(13)
            SQL = SQL + "        '001' AS TipoMovimento , " + Chr(13)
            SQL = SQL + "        '5102' AS Cfop , " + Chr(13)
            SQL = SQL + "        Ecf , " + Chr(13)
            SQL = SQL + "        SUM (Desconto)As Desconto , " + Chr(13)
            SQL = SQL + "        SUM (Total)As ValorContabil , " + Chr(13)
            SQL = SQL + "        SUM (Total)As ValorTotal , " + Chr(13)
            SQL = SQL + "        'INTEGRAÇÃO SUPERUS CHAVE REGISTRO : '||TO_CHAR(ChaveRegistro) AS Observacao , " + Chr(13)
            SQL = SQL + "        SUM (ValorIcms)As Icms , " + Chr(13)
            SQL = SQL + "        SUM (DECODE (ValorIcms , 0 , Total))As  BaseIcms , " + Chr(13)
            SQL = SQL + "        NULL AS EstoqueOk , " + Chr(13)
            SQL = SQL + "        NULL AS CanceladoOk , " + Chr(13)
            SQL = SQL + "        " + MSqlStr(UsuarioOracle) + " AS UsuarioCadastro , " + Chr(13)
            SQL = SQL + "        0 AS IcmsSt , " + Chr(13)
            SQL = SQL + "        0 AS BaseIcmsSt , " + Chr(13)
            SQL = SQL + "        LPAD (ChaveRegistro,10,'0') AS RegFiscal , " + Chr(13)
            SQL = SQL + "        'X' AS ConferidoOk , " + Chr(13)
            SQL = SQL + "        SUM (Cancelados)As Cancelado , " + Chr(13)
            SQL = SQL + "        Min (Cupom)As Inicial , " + Chr(13)
            SQL = SQL + "        Max (Cupom)As Final , " + Chr(13)
            SQL = SQL + "        NULL AS BloqueioFinal , " + Chr(13)
            SQL = SQL + "        NULL AS RegContabil , " + Chr(13)
            SQL = SQL + "        NULL AS GemsOk , " + Chr(13)
            SQL = SQL + "        NULL AS GerencialOk , " + Chr(13)
            SQL = SQL + "        0 AS Comissao , " + Chr(13)
            SQL = SQL + "        0 AS ValorGlobal , " + Chr(13)
            SQL = SQL + "        '0000' AS Associado , " + Chr(13)
            SQL = SQL + "        NULL AS GemsGerencialOk , " + Chr(13)
            SQL = SQL + "       0 AS DescontoRateio , " + Chr(13)
            SQL = SQL + "       NULL AS  Contador , " + Chr(13)
            SQL = SQL + "       NULL AS  ContadorZ , " + Chr(13)
            SQL = SQL + "       NULL AS  ContadorOrdem , " + Chr(13)
            SQL = SQL + "       NULL AS GtFinal , " + Chr(13)
            SQL = SQL + "       SUM (Total)As VendaBruta , " + Chr(13)
            SQL = SQL + "       SUM (PisBase)As BasePis , " + Chr(13)
            SQL = SQL + "       SUM (Pis)As ValorPis , " + Chr(13)
            SQL = SQL + "       SUM (CofinsBase)As BaseCofins , " + Chr(13)
            SQL = SQL + "       SUM (Cofins)As ValorCofins , " + Chr(13)
            SQL = SQL + "       0 AS  PisRetfonte , " + Chr(13)
            SQL = SQL + "       0 AS  CofinsRetfonte , " + Chr(13)
            SQL = SQL + "       0 AS Iss" + Chr(13)
            SQL = SQL + " FROM   VendaEcfCupomItemTmp" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " Registro , " + Chr(13)
            SQL = SQL + " Empresa , " + Chr(13)
            SQL = SQL + " Data , " + Chr(13)
            SQL = SQL + " Ecf," + Chr(13)
            SQL = SQL + " ChaveRegistro" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '******************************************* VENDAECFCUPOM **********************************************************
            '********************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaEcfCupom (" + Chr(13)
            SQL = SQL + "                  Registro , " + Chr(13)
            SQL = SQL + "                  Cupom , " + Chr(13)
            SQL = SQL + "                  Situacao , " + Chr(13)
            SQL = SQL + "                  CpfCnpj , " + Chr(13)
            SQL = SQL + "                  Total , " + Chr(13)
            SQL = SQL + "                  Acrescimo , " + Chr(13)
            SQL = SQL + "                  Desconto , " + Chr(13)
            SQL = SQL + "                  Cancelados)" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " Registro , " + Chr(13)
            SQL = SQL + " Cupom , " + Chr(13)
            SQL = SQL + " Situacao ," + Chr(13)
            SQL = SQL + " Max (CnpjCpf), " + Chr(13)
            SQL = SQL + " NVL (SUM (Total), 0) AS Total , " + Chr(13)
            SQL = SQL + " NVL (SUM (Acrescimo), 0) AS Acrescimo , " + Chr(13)
            SQL = SQL + " NVL (SUM (Desconto), 0) AS Desconto , " + Chr(13)
            SQL = SQL + " NVL (SUM (Cancelamento), 0) AS Cancelados" + Chr(13)
            SQL = SQL + " FROM   VendaEcfCupomItemTmp" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " Numero_Cfe , Situacao_Cupom"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            
            
            
            
            
            
            
            '********************************************************************************************************************
            '************************************************************************************************************************
            '********************************************* VENDAECFFISCAIS 2 ****************************************************************
            '************************************************************************************************************************
        '********************************************* VENDAECFITEM 3 ****************************************************************
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOM 4 *************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOMITEM 4 *************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOMNFCE 4 *************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        
        
    
    
    
    
    

            TblConsChRg.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsChRg = Nothing
    
    
    
    
    
    
    
    
    
    
    
     
    
    
    
    
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFFISCAIS (" + Chr(13)
        '****************************************************************************************************************************
        SQL = " SELECT DISTINCT DECODE (CODIGO,9999999,'0',CODIGO) AS PRODUTO" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY CODIGO" + Chr(13)
        SQL = SQL + " MINUS " + Chr(13)
        SQL = SQL + " SELECT REFERENCIA FROM CadProduto"
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            Ms = "PRODUTOS NÃO CADASTRADOS" + Chr(13)
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                Codigo = MVal(TblConsProd("Produto"))
                Ms = Ms + Chr(13) + "COD.LINNER  :" + PFormat(Codigo, "#####-#") + Chr(13)
                Ms = Ms + "REF.SUPERUS :" + PFormat(Codigo, "###############") + Chr(13)
                TblConsProd.MoveNext
            Wend
            Screen.MousePointer = 0
            MsgBox Ms + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " Tipo AS Tipo," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(UNITARIO),0) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(BASEICMS),0) AS BASEICMS," + Chr(13)
        SQL = SQL + " NVL(SUM(REDUCAO),0) AS REDUCAO," + Chr(13)
        SQL = SQL + " NVL(SUM(CUSTO),0) AS CUSTO," + Chr(13)
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(PISBASE),0) AS PISBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(PIS),0) AS PIS," + Chr(13)
        SQL = SQL + " NVL(SUM(COFINSBASE),0) AS COFINSBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(COFINS),0) AS COFINS," + Chr(13)
        SQL = SQL + " MAX(DECRETO) AS DECRETO"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND Situacao <> 'C'" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Tipo" + Chr(13)
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
           TblConsProd.MoveFirst
           While Not (TblConsProd.EOF)
                If TblConsProd("Tipo") <> "CANC" Then
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30000-4"): Des = "ISENTAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "18" Then Produto = MSqlStr("30001-2"): Des = "ALIQUOTA 18.00 %": Icms = 18: GoTo 500
                    If TblConsProd("Tipo") = "7" Then Produto = MSqlStr("30002-0"): Des = "ALIQUOTA 7.00 %": Icms = 7: GoTo 500
                    If TblConsProd("Tipo") = "12" Then Produto = MSqlStr("30003-9"): Des = "ALIQUOTA 12.00 %": Icms = 12: GoTo 500
                    If TblConsProd("Tipo") = "25" Then Produto = MSqlStr("30004-7"): Des = "ALIQUOTA 25.00 %": Icms = 25: GoTo 500
                    If TblConsProd("Tipo") = "ST" Then Produto = MSqlStr("30005-5"): Des = "SUBST.TRIBUT.": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "2.16" Then Produto = MSqlStr("30006-3"): Des = "ALIQUOTA 2.16 %": Icms = 2.16: GoTo 500
                    If TblConsProd("Tipo") = "3.1" Then Produto = MSqlStr("30007-1"): Des = "ALIQUOTA 3.10 %": Icms = 3.1: GoTo 500
                    If TblConsProd("Tipo") = "8.4" Then Produto = MSqlStr("30008-0"): Des = "ALIQUOTA 8.40 %": Icms = 8.4: GoTo 500
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30009-8"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "G" Then Produto = MSqlStr("30010-1"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "8" Then Produto = MSqlStr("30011-0"): Des = "ALIQUOTA 8.00 %": Icms = 8: GoTo 500
                    If TblConsProd("Tipo") = "13" Then Produto = MSqlStr("30012-8"): Des = "ALIQUOTA 13.00 %": Icms = 13: GoTo 500
                    If TblConsProd("Tipo") = "19" Then Produto = MSqlStr("30013-6"): Des = "ALIQUOTA 19.00 %": Icms = 19: GoTo 500
                    If TblConsProd("Tipo") = "26" Then Produto = MSqlStr("30014-4"): Des = "ALIQUOTA 26.00 %": Icms = 26: GoTo 500
                    If TblConsProd("Tipo") = "3" Then Produto = MSqlStr("30015-2"): Des = "ALIQUOTA 3.00 %": Icms = 3: GoTo 500
                    If TblConsProd("Tipo") = "9" Then Produto = MSqlStr("30016-0"): Des = "ALIQUOTA 9.00 %": Icms = 9: GoTo 500
                    If TblConsProd("Tipo") = "17" Then Produto = MSqlStr("30017-9"): Des = "ALIQUOTA 17.00 %": Icms = 17: GoTo 500
                    If TblConsProd("Tipo") = "27" Then Produto = MSqlStr("30018-7"): Des = "ALIQUOTA 27.00 %": Icms = 27: GoTo 500
                    If TblConsProd("Tipo") = "11" Then Produto = MSqlStr("30019-0"): Des = "ALIQUOTA 11.00 %": Icms = 11: GoTo 500
                    If TblConsProd("Tipo") = "11.9" Then Produto = MSqlStr("30019-5"): Des = "ALIQUOTA 11.90 %": Icms = 11.9: GoTo 500
                    If TblConsProd("Tipo") = "12.71" Then Produto = MSqlStr("30020-9"): Des = "ALIQUOTA 12.71 %": Icms = 12.71: GoTo 500
                    If TblConsProd("Tipo") = "7.41" Then Produto = MSqlStr("30021-7"): Des = "ALIQUOTA 7.41 %": Icms = 7.41: GoTo 500
                    If TblConsProd("Tipo") = "29" Then Produto = MSqlStr("30022-5"): Des = "ALIQUOTA 29.00 %": Icms = 29: GoTo 500
                    If TblConsProd("Tipo") = "35" Then Produto = MSqlStr("30023-3"): Des = "ALIQUOTA 35.00 %": Icms = 35: GoTo 500
                    If TblConsProd("Tipo") = "21" Then Produto = MSqlStr("30024-1"): Des = "ALIQUOTA 21.00 %": Icms = 21: GoTo 500
                    If TblConsProd("Tipo") = "20" Then Produto = MSqlStr("30025-0"): Des = "ALIQUOTA 20.00 %": Icms = 20: GoTo 500
                    If TblConsProd("Tipo") = "5.6" Then Produto = MSqlStr("30026-8"): Des = "ALIQUOTA 5.60 %": Icms = 5.6: GoTo 500
                    If TblConsProd("Tipo") = "14" Then Produto = MSqlStr("30027-6"): Des = "ALIQUOTA 14.00 %": Icms = 14: GoTo 500
                    If TblConsProd("Tipo") = "38" Then Produto = MSqlStr("30028-4"): Des = "ALIQUOTA 38.00 %": Icms = 38: GoTo 500
                    If TblConsProd("Tipo") = "18.9" Then Produto = MSqlStr("30029-9"): Des = "ALIQUOTA 18.90 %": Icms = 18.9: GoTo 500
                    If TblConsProd("Tipo") = "3.6" Then Produto = MSqlStr("30030-6"): Des = "ALIQUOTA 3.60 %": Icms = 3.6: GoTo 500
                    If TblConsProd("Tipo") = "3.2" Then Produto = MSqlStr("30031-4"): Des = "ALIQUOTA 3.20 %": Icms = 3.2: GoTo 500
                    If TblConsProd("Tipo") = "37" Then Produto = MSqlStr("30032-2"): Des = "ALIQUOTA 37.00 %": Icms = 37: GoTo 500
                    If TblConsProd("Tipo") = "23" Then Produto = MSqlStr("30033-0"): Des = "ALIQUOTA 23.00 %": Icms = 23: GoTo 500
                    If Left(TblConsProd("Tipo"), 1) = "N" Then Produto = MSqlStr("30034-9"): Des = "NÃO TRIB": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "4.5" Then Produto = MSqlStr("30035-7"): Des = "ALIQUOTA 4.50 %": Icms = 4.5: GoTo 500
                    If TblConsProd("Tipo") = "17.5" Then Produto = MSqlStr("30036-5"): Des = "ALIQUOTA 17.50 %": Icms = 17.5: GoTo 500
                    If TblConsProd("Tipo") = "41" Then Produto = MSqlStr("30037-3"): Des = "ALIQUOTA 41 %": Icms = 41: GoTo 500
                    Me.Hide
                    MsgBox "ALIQUOTA NÃO DEFINIDA : " + MNull(TblConsProd("Tipo")) + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
                    Me.Show: DoEvents
                    ImportacaoCancelada = True: Exit Sub
                    GoTo 600
500
                    SQL = "SELECT 1 FROM VENDAECFITEM WHERE REGISTRO = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + "AND PRODUTO = " + Produto
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        SQL = " INSERT INTO" + Chr(13)
                        SQL = SQL + " VENDAECFITEM (" + Chr(13)
                        SQL = SQL + "                  REGISTRO," + Chr(13)
                        SQL = SQL + "                  SEQUENCIA," + Chr(13)
                        SQL = SQL + "                  PRODUTO," + Chr(13)
                        SQL = SQL + "                  QUANTIDADE," + Chr(13)
                        SQL = SQL + "                  UNITARIO," + Chr(13)
                        SQL = SQL + "                  ICMS," + Chr(13)
                        SQL = SQL + "                  DESCONTO," + Chr(13)
                        SQL = SQL + "                  BASEICMS," + Chr(13)
                        SQL = SQL + "                  REDUCAO," + Chr(13)
                        SQL = SQL + "                  CUSTO," + Chr(13)
                        SQL = SQL + "                  NOME," + Chr(13)
                        SQL = SQL + "                  UNIDADE," + Chr(13)
                        SQL = SQL + "                  TOTAL," + Chr(13)
                        SQL = SQL + "                  PISBASE," + Chr(13)
                        SQL = SQL + "                  PIS," + Chr(13)
                        SQL = SQL + "                  COFINSBASE," + Chr(13)
                        SQL = SQL + "                  COFINS," + Chr(13)
                        SQL = SQL + "                  DECRETO)" + Chr(13)
                        SQL = SQL + " VALUES(" + Chr(13)
                        SQL = SQL + " " + MSqlStr(Registro) + " ," + Chr(13)                                                                                'REGISTRO
                        SQL = SQL + " '00'," + Chr(13)                                                                                                      'SEQUENCIA
                        SQL = SQL + " " + Produto + "," + Chr(13)
                        SQL = SQL + MSqlNum("1") + "," + Chr(13)                                                                                            'QUANTIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'UNITARIO
                        SQL = SQL + MSqlNum(Icms) + "," + Chr(13)                                                                                           'ICMS
                        SQL = SQL + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                                                        'DESCONTO
                        SQL = SQL + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                                                        'BASEICMS
                        SQL = SQL + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                                         'REDUCAO
                        SQL = SQL + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                                           'CUSTO
                        SQL = SQL + MSqlStr(Des) + "," + Chr(13)                                                                                            'NOME
                        SQL = SQL + MSqlStr("UN") + "," + Chr(13)                                                                                           'UNIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'TOTAL
                        SQL = SQL + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                                         'PISBASE
                        SQL = SQL + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                                             'PIS
                        SQL = SQL + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                                                      'COFINSBASE
                        SQL = SQL + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                                          'COFINS
                        SQL = SQL + MSqlNum(TblConsProd("Decreto")) + ")" + Chr(13)                                                                         'DECRETO
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE VENDAECFITEM SET "
                        SQL = SQL + "DESCONTO = DESCONTO + " + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                              'DESCONTO
                        SQL = SQL + "BASEICMS = BASEICMS + " + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                              'BASEICMS
                        SQL = SQL + "Reducao = Reducao +" + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                  'REDUCAO
                        SQL = SQL + "Custo = Custo +" + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                        'CUSTO
                        SQL = SQL + "Total = Total +" + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                        'TOTAL
                        SQL = SQL + "PisBase = PisBase +" + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                  'PISBASE
                        SQL = SQL + "Pis = Pis + " + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                             'PIS
                        SQL = SQL + "CofinsBase = CofinsBase +" + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                         'COFINSBASE
                        SQL = SQL + "Cofins = Cofins +" + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                     'COFINS
                        SQL = SQL + "Unitario = Unitario +" + MSqlNum(TblConsProd("Unitario")) + Chr(13)                                                     'UNITARIO
                        SQL = SQL + "WHERE PRODUTO = " + AspTip + "30000-4" + AspTip
                        SQL = SQL + "AND REGISTRO = " + MSqlStr(Registro) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
600
                End If
                TblConsProd.MoveNext
            Wend
        End If
        Set TblConsProd = Nothing
       '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFPROD (" + Chr(13)
        SQL = SQL + "                  REGISTRO," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  UNITARIO," + Chr(13)
        SQL = SQL + "                  TOTAL)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "AS REGISTRO," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo) AS PRODUTO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.QUANTIDADE),0) AS QUANTIDADE," + Chr(13)
        SQL = SQL + " ROUND(NVL(SUM(V.QUANTIDADE * UNITARIO) / SUM(QUANTIDADE),0),4) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.TOTAL),0) AS TOTAL"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.CODIGO) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   V.TOTAL > " + MSqlNum("0") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOM ************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOM (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  CUPOM," + Chr(13)
        SQL = SQL + "                  SITUACAO," + Chr(13)
        SQL = SQL + "                  CPFCNPJ," + Chr(13)
        SQL = SQL + "                  Total," + Chr(13)
        SQL = SQL + "                  ACRESCIMO," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  CANCELADOS)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " LPAD(NUMERO_CFE,6,'0') AS CUPOM , " + Chr(13)
        SQL = SQL + " DECODE(SITUACAO_CUPOM,'P','00',DECODE(SITUACAO_CUPOM,'C','02',SITUACAO_CUPOM))," + Chr(13)
        SQL = SQL + " MAX(CNPJCPF)," + Chr(13)
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(ACRESCIMO),0) AS ACRESCIMO," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(CANCELAMENTO),0) AS CANCELADOS" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
'        SQL = SQL + " AND SITUACAO = " + MSqlStr("P") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " NUMERO_CFE,SITUACAO_CUPOM"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOMITEM (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  CUPOM," + Chr(13)
        SQL = SQL + "                  SEQUENCIA," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  QUANTCANCEL," + Chr(13)
        SQL = SQL + "                  UNIDADE," + Chr(13)
        SQL = SQL + "                  TOTAL," + Chr(13)
        SQL = SQL + "                  ACRESCIMO," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  CANCELADOS," + Chr(13)
        SQL = SQL + "                  ALIQUOTA," + Chr(13)
        SQL = SQL + "                  VALORICMS," + Chr(13)
        SQL = SQL + "                  CST," + Chr(13)
        SQL = SQL + "                  CFOP," + Chr(13)
        SQL = SQL + "                  CSTPIS," + Chr(13)
        SQL = SQL + "                  CSTCOFINS," + Chr(13)
        SQL = SQL + "                  PISBASE," + Chr(13)
        SQL = SQL + "                  PIS," + Chr(13)
        SQL = SQL + "                  COFINSBASE," + Chr(13)
        SQL = SQL + "                  COFINS," + Chr(13)
        SQL = SQL + "                  AliquotaPis," + Chr(13)
        SQL = SQL + "                  AliquotaCofins," + Chr(13)
        SQL = SQL + "                  Serie," + Chr(13)
        SQL = SQL + "                  Chave_Acesso," + Chr(13)
        SQL = SQL + "                  Tanque," + Chr(13)
        SQL = SQL + "                  Bico," + Chr(13)
        SQL = SQL + "                  Aliquota_Fcp," + Chr(13)
        SQL = SQL + "                  Valor_Fcp" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " LPAD(V.NUMERO_CFE,6,'0') AS CUPOM , " + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.SEQUENCIA,'0000'))," + Chr(13)
        'SQL = SQL + " REPLACE(TRIM(TO_CHAR(V.CODIGO/10,'00000.0')),'.','-') AS PRODUTO," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo) AS PRODUTO," + Chr(13)
        SQL = SQL + " V.QUANTIDADE," + Chr(13)
        SQL = SQL + " V.QTDE_CANCELADO" + "," + Chr(13)
        SQL = SQL + " V.EMBALAGEM," + Chr(13)
        SQL = SQL + " V.TOTAL," + Chr(13)
        SQL = SQL + " V.ACRESCIMO," + Chr(13)
        SQL = SQL + " V.DESCONTO," + Chr(13)
        SQL = SQL + " V.CANCELAMENTO, " + Chr(13)
        SQL = SQL + " V.ICMS, " + Chr(13)
        SQL = SQL + " V.VALORICMS, " + Chr(13)
        SQL = SQL + " V.CSTICMS," + Chr(13)
        SQL = SQL + " V.CFOP," + Chr(13)
        SQL = SQL + " V.CSTPIS," + Chr(13)
        SQL = SQL + " V.CSTCOFINS," + Chr(13)
        SQL = SQL + " V.PISBASE," + Chr(13)
        SQL = SQL + " V.PIS," + Chr(13)
        SQL = SQL + " V.COFINSBASE," + Chr(13)
        SQL = SQL + " V.COFINS," + Chr(13)
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                     'ALIQUOTAPIS
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                                  'ALIQUOTACOFINS
        SQL = SQL + " SUBSTR(LPAD(REPLACE(V.NUMERO_SERIE,'-',''),20,'0'),12,9)," + Chr(13)
        SQL = SQL + " V.CHAVE_ACESSO," + Chr(13)
        SQL = SQL + " DECODE(V.TANQUE,NULL,NULL,LPAD(V.TANQUE,2,'0'))," + Chr(13)
        SQL = SQL + " DECODE(V.BICO,NULL,NULL,LPAD(V.BICO,2,'0'))," + Chr(13)
        SQL = SQL + " V.Aliquota_Fcp," + Chr(13)
        SQL = SQL + " V.Valor_Fcp" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + "  V, CadProduto P " + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.CODIGO) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   V.SITUACAO <> 'C'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOMNFCE " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " LPAD(V.NUMERO_CFE,6,'0') AS CUPOM," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.SEQUENCIA,'0000'))," + Chr(13)
        SQL = SQL + " V.OPERACAO            , " + Chr(13)
        SQL = SQL + " V.CHAVE_ACESSO        , " + Chr(13)
        SQL = SQL + " SUBSTR(LPAD(REPLACE(V.NUMERO_SERIE_HARDWARE,'-',''),20,'0'),12,9)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".NFCE" + Link + " V" + Chr(13)
       'SQL = SQL + " WHERE V.Operacao NOT IN ('105','112') " + Chr(13)    ' AMANDA 09/02/2018
        SQL = SQL + " WHERE V.Operacao NOT IN ('112') " + Chr(13)
        SQL = SQL + " AND   V.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
        SQL = SQL + " AND (v.LOJA,v.DATA,v.PDV) IN (" + Chr(13)
        SQL = SQL + "        (SELECT CASE" + Chr(13)
        SQL = SQL + "                     WHEN V.Loja <> Vi.Loja THEN" + Chr(13)
        SQL = SQL + "                                                (SELECT L1.Codigo" + Chr(13)
        SQL = SQL + "                                                 FROM  " + CaminhoSistemaTerceiros + ".Loja" + Link + " L1" + Chr(13)
        SQL = SQL + "                                                 WHERE L1.LojaNota = L.Codigo" + Chr(13)
        SQL = SQL + "                                                 AND   L1.LojaNota <> L1.Codigo" + Chr(13)
        SQL = SQL + "                                                 AND   L1.Codigo = V.Loja" + Chr(13)
        SQL = SQL + "                                                 )" + Chr(13)
        SQL = SQL + "                                             ELSE" + Chr(13)
        SQL = SQL + "                                                 L.Codigo" + Chr(13)
        SQL = SQL + "                                             END AS Loja," + Chr(13)
        SQL = SQL + "          Vi.Data," + Chr(13)
        SQL = SQL + "          Vi.Ecf" + Chr(13)
        SQL = SQL + "          FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasEcf" + Link + " Vi, " + Chr(13)
        SQL = SQL + "                " + CaminhoSistemaTerceiros + ".Loja" + Link + " L " + Chr(13)
        SQL = SQL + "          WHERE Vi.Empresa = L.NumeroLoja" + Chr(13)
        SQL = SQL + "          AND   ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        SQL = SQL + "                                                       )" + Chr(13)
        SQL = SQL + "    AND (V.Loja, V.Data, V.Pdv, V.Numero_Cfe, V.Numero_Nfc," + Chr(13)
        SQL = SQL + "         TRIM(TO_CHAR(V.Operacao, '000'))) IN" + Chr(13)
        SQL = SQL + "        (SELECT X.Loja" + Chr(13)
        SQL = SQL + "               ,X.Data" + Chr(13)
        SQL = SQL + "               ,X.Pdv" + Chr(13)
        SQL = SQL + "               ,X.Numero_Cfe AS Cupom" + Chr(13)
        SQL = SQL + "               ,X.Numero_Nfc" + Chr(13)
        SQL = SQL + "               ,MAX(TRIM(TO_CHAR(X.Operacao, '000')))" + Chr(13)
        SQL = SQL + "           FROM  " + CaminhoSistemaTerceiros + ".Nfce" + Link + " X" + Chr(13)
        SQL = SQL + "         WHERE X.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
        SQL = SQL + "           AND V.Numero_Nfc = X.Numero_Nfc" + Chr(13)
       'SQL = SQL + "           AND X.Operacao NOT IN ('105','112') " + Chr(13) ' AMANDA 09/02/2018
        SQL = SQL + "           AND X.Operacao NOT IN ('112') " + Chr(13)
        SQL = SQL + "          GROUP BY X.Loja" + Chr(13)
        SQL = SQL + "                  ,X.Data" + Chr(13)
        SQL = SQL + "                  ,X.Pdv" + Chr(13)
        SQL = SQL + "                  ,X.Numero_Cfe" + Chr(13)
        SQL = SQL + "                  ,X.Numero_Nfc)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************************************
        '*********************************** SUBINDO VALORES DOS ITENS CANCELADOS *****************************************************
        '******************************************************************************************************************************
        SQL = "SELECT V.ChaveRegistro " + Chr(13)
        SQL = SQL + " ,LPAD(V.NUMERO_CFE,6,'0') AS CUPOM  " + Chr(13)
        SQL = SQL + " ,P.Codigo " + Chr(13)
        SQL = SQL + " ,V.Qtde_Cancelado " + Chr(13)
        SQL = SQL + " ,V.Cancelamento " + Chr(13)
        SQL = SQL + " ,TRIM(TO_CHAR(V.Sequencia,'0000')) AS Sequencia " + Chr(13)
        SQL = SQL + " ,V.Embalagem " + Chr(13)
        SQL = SQL + " ,V.Desconto " + Chr(13)
        SQL = SQL + " ,V.ICMS " + Chr(13)
        SQL = SQL + " ,V.CstIcms " + Chr(13)
        SQL = SQL + " ,V.CFOP " + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.CODIGO) = P.Referencia" + Chr(13)
        SQL = SQL + " AND V.Qtde_Cancelado > " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND V.Cancelamento > " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND V.TOTAL = " + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND V.Situacao = 'C'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT COUNT(*) FROM VendaEcfCupomItem" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Codigo")) + Chr(13)
                SQL = SQL + " AND Cupom = " + MSqlStr(TblCons("Cupom")) + Chr(13)
                SQL = SQL + " AND Total > " + MSqlNum("0") + Chr(13)
                Set TblCons1 = AbreTabela.SqlSELECT(SQL)
                If TblCons1(0) <> 0 Then
                    SQL = "UPDATE VendaEcfCupomItem " + Chr(13)
                    SQL = SQL + " SET QuantCancel = " + MSqlNum(TblCons("Qtde_Cancelado")) + Chr(13)
                    SQL = SQL + " ,Cancelados = " + MSqlNum(TblCons("Cancelamento")) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + " AND Cupom = " + MSqlStr(TblCons("Cupom")) + Chr(13)
                    SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Codigo")) + Chr(13)
                    SQL = SQL + " AND ROWNUM = " + MSqlNum("1") + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO VENDAECFCUPOMITEM (Registro, CUPOM, SEQUENCIA, PRODUTO, QUANTIDADE, QUANTCANCEL," + Chr(13)
                    SQL = SQL + " UNIDADE, TOTAL, ACRESCIMO, DESCONTO, CANCELADOS, ALIQUOTA, CST, VALORICMS, CFOP, PISBASE," + Chr(13)
                    SQL = SQL + " PIS, COFINSBASE, COFINS, AliquotaPis, AliquotaCofins" + Chr(13)
                    SQL = SQL + " ) VALUES ( " + Chr(13)
                    SQL = SQL + " " + MSqlStr(Registro) + ", " + Chr(13)
                    SQL = SQL + " " + MSqlStr(TblCons("Cupom")) + ", " + MSqlStr(TblCons("Sequencia")) + ", " + MSqlStr(TblCons("Codigo")) + ", " + Chr(13)
                    SQL = SQL + " " + MSqlNum("0") + ", " + MSqlNum(TblCons("Qtde_Cancelado")) + ", " + MSqlStr(MNull(TblCons("Embalagem"))) + ", " + Chr(13)
                    SQL = SQL + " " + MSqlNum("0") + ", " + MSqlNum("0") + ", " + MSqlNum(TblCons("Desconto")) + ", " + MSqlNum(TblCons("Cancelamento")) + ", " + Chr(13)
                    SQL = SQL + " " + MSqlNum(TblCons("Icms")) + ", " + MSqlStr(TblCons("CstIcms")) + ", " + MSqlNum("0") + ", " + MSqlNum(TblCons("CFOP")) + ", " + Chr(13)
                    SQL = SQL + " " + MSqlNum("0") + ", " + MSqlNum("0") + ", " + MSqlNum("0") + ", " + MSqlNum("0") + ", " + MSqlNum("0") + ", " + MSqlNum("0") + ") " + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***************************************************************************************************************
                End If
                TblCons.MoveNext
            Wend
        End If
        '****************************************************************************************************************************
        '******************************************** INUTILIZADOS ******************************************************************
        '****************************************************************************************************************************
        SQL = "UPDATE VendaEcfCupom SET " + Chr(13)
        SQL = SQL + " Situacao = '05'" + Chr(13)
        SQL = SQL + " WHERE (Registro,Cupom) IN (SELECT N.Registro,N.Cupom" + Chr(13)
        SQL = SQL + "                            FROM   VendaEcfCupomNfce N,VendaEcf V" + Chr(13)
        SQL = SQL + "                            WHERE  N.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                            AND    V.Empresa  = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                            AND    V.Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                            AND    N.Operacao = " + MSqlStr("105") + Chr(13)
        SQL = SQL + "                           )" + Chr(13)
        SQL = SQL + " AND Situacao <> '05'"
        AbreTabela.SqlSELECT (SQL)
        '******************************************** EMPRESA SIMPLES NACIONAL ******************************************************
        '****************************************************************************************************************************
        ' FEITO NO LINNER POIS NO SUPERUS NÃO TINHA CONDIÇÕES DE FAZER - DARLAN 13/04/2017
        '****************************************************************************************************************************
        If RegApur = 0 And SimplesCst090 <> "" Then
            SQL = " DELETE VendaEcfItemTmp"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO   " + Chr(13)
            SQL = SQL + " VendaEcfItemTmp (" + Chr(13)
            SQL = SQL + "                  Registro," + Chr(13)
            SQL = SQL + "                  Sequencia," + Chr(13)
            SQL = SQL + "                  Produto," + Chr(13)
            SQL = SQL + "                  Quantidade," + Chr(13)
            SQL = SQL + "                  Unitario," + Chr(13)
            SQL = SQL + "                  Icms," + Chr(13)
            SQL = SQL + "                  Desconto," + Chr(13)
            SQL = SQL + "                  BaseIcms," + Chr(13)
            SQL = SQL + "                  Reducao," + Chr(13)
            SQL = SQL + "                  Custo," + Chr(13)
            SQL = SQL + "                  Nome," + Chr(13)
            SQL = SQL + "                  Unidade," + Chr(13)
            SQL = SQL + "                  Total," + Chr(13)
            SQL = SQL + "                  PisBase," + Chr(13)
            SQL = SQL + "                  Pis," + Chr(13)
            SQL = SQL + "                  CofinsBase," + Chr(13)
            SQL = SQL + "                  Cofins" + Chr(13)
            SQL = SQL + "               )" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + "        " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("01") + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("30000-4") + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(1) + "," + Chr(13)
            SQL = SQL + "            SUM(Total)" + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("NÃO TRIB") + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("UN") + "," + Chr(13)
            SQL = SQL + "            SUM(Total)" + "," + Chr(13)
            SQL = SQL + "            SUM(PisBase)" + "," + Chr(13)
            SQL = SQL + "            SUM(Pis)" + "," + Chr(13)
            SQL = SQL + "            SUM(CofinsBase)" + "," + Chr(13)
            SQL = SQL + "            SUM(Cofins)" + " " + Chr(13)
            SQL = SQL + " FROM   VendaEcfItem" + Chr(13)
            SQL = SQL + " WHERE  Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " DELETE VendaEcfItem" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO VendaEcfItem" + Chr(13)
            SQL = SQL + " SELECT * FROM VendaEcfItemTmp"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcf SET" + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcfFiscais SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsBase," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " IcmsBase = 0," + Chr(13)
            SQL = SQL + " IcmsImposto = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcfCupomItem SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        
1000
        TblConsVendaEcf.MoveNext
   ' Wend
    Set TblConsVendaEcf = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Mips()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim RegDenuncia As Boolean
    Dim VerEstProc As Integer
    '****************************************************************************************************************************
    Sistema = "Mips"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('3','4') " + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - ESTGEMS
    '****************************************************************************************************************************
    Sequence = UCase("Linner.Seq_EstGems" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
        CriaObjeto (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM Seq_EstGems" + EmpresaBase + " FOR " + Sequence
        CriaObjeto (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OpIncluirDenuncia.Value = True Or OpSomenteDenuncia.Value = True Then
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(vEmpDenunciaDes)
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblEstGems("Registro")) Then
            RegistroDenuncia = CStr(vEmpDenunciaDes) + "000000"
        Else
            RegistroDenuncia = CStr(Val(TblEstGems("Registro")))
        End If
        Set TblEstGems = Nothing
    End If
    '****************************************************************************************************************************
    SQL = " SELECT ChaveRegistro,Data,Sum(Total)as Total,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + " WHERE Loja = " + MSqlNum(vEmpDenunciaOrigem) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + " WHERE Loja IN (" + MSqlNum(EmpresaOrigem) + "," + MSqlNum(vEmpDenunciaOrigem) + ")" + Chr(13)
    Else
        SQL = SQL + " WHERE Loja = " + CStr(EmpresaOrigem) + Chr(13)
    End If
    SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Total > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   (Entrada_Saida,ChaveRegistro)" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT SUBSTR(RegFiscal,1,1) AS TipoNota,SUBSTR(RegFiscal,3) AS ChaveRegistro FROM EstGems " + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + "                                  WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + " WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
    Else
        SQL = SQL + "                                      WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    End If
    SQL = SQL + "                                      AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                      AND   RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + "                                     )" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
   'SQL = SQL + " AND   TipoNota = " + MSqlStr("E") + Chr(13)                       '>>>>>>>>>>>>>>>>>>>> PARA TESTE
   'SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(607779) + Chr(13)               '>>>>>>>>>>>>>>>>>>>> PARA TESTE
    SQL = SQL + " GROUP BY ChaveRegistro,Data,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao"
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        XTermometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        
        
        RegDenuncia = False
        If OpSomenteDenuncia = True Or OpIncluirDenuncia = True Then
            If PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Empresa")), "####"), "Emp"), "##") = vEmpDenunciaDes Then
                RegDenuncia = True
                RegistroDenuncia = PSqlRegistro("EstGems", vEmpDenunciaDes)
            Else
                '****************************************************************************************************************************
                'Registro = PSqlRegistro("EstGems", EmpresaBase)
                '****************************************************************************************************************************
                SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
                '****************************************************************************************************************************
            End If
        Else
            '********************************************************************************************************************************
            'Registro = PSqlRegistro("EstGems", EmpresaBase)
            '********************************************************************************************************************************
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
            Set TblEstGems = AbreTabela.SqlSELECT(SQL)
            Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "######")
            Set TblEstGems = Nothing
            '********************************************************************************************************************************
        End If
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        Data = TblConsEstgems("Data")
        Prazo = "0"
        'Empresa = PFormat(TblConsEstGems("Loja"), "##")
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = "000"
        If TblConsEstgems("Entrada_Saida") = "S" Then CfopTrOk = False
        If TblConsEstgems("Entrada_Saida") = "E" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "4"
            EmpresaEntrada = ""
            'EmpresaSaida = PFormat(TblConsEstGems("Loja"), "##")
            EmpresaSaida = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
            '********************************************************************************************************************
        Else
            TipoGems = "3"
            'EmpresaEntrada = PFormat(TblConsEstGems("Loja"), "##")
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
            EmpresaSaida = ""
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '********************************************* CONTABIL 2 ***************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsEstgems("Documento"), "######")
        DocumentoSerie = "00"
        DocumentoEspecie = "RQ"
        DocumentoData = TblConsEstgems("Data")
        DocumentoEmitente = PFormat(TblConsEstgems("Loja"), "{#####-#}")
        '****************************************************************************************************************************
        SQL = " SELECT CnpjCpf FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
        Else
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        TipoMovimento = PFormat(TblConsEstgems("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = "0000"
        Ipi = 0
        Icms = 0
        IcmsDevido = 0
        '****************************************************************************************************************************
        SegFrete = 0
        DespAces = 0
        DespDiversas = 0
        Desconto = 0
        DescontoProduto = 0
        PautaFiscal = 0
        AReceber = 0
        BaseIpi = 0
        BaseIcms = 0
        ValorContabil = 0
        ValorTotal = MVal(TblConsEstgems("Total"))
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########") + " " + Trim(TblConsEstgems("Observacao"))
        ContabilCalcular = ""
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = 0
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        PagarCalcular = ""
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        FiscaisCalcular = ""
        GnreValor = 0
        GnreData = ""
        GareValor = 0
        GareNaoCalc = ""
        '****************************************************************************************************************************
        RegFiscal = TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########")
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        NCpo = 0
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
            If RegDenuncia = True Then
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = RegistroDenuncia: CpoMas(NCpo) = "########"
            Else
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
            End If
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        End If
        '****************************************************************************************************************************
        '********************************************* CADASTRO 1 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* CONTABIL 2 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Round(Icms, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = Round(IcmsDevido, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        '****************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSFISCAIS (" + Chr(13)
        SQL = SQL + "                 REGISTRO," + Chr(13)
        SQL = SQL + "                 ALIQUOTA," + Chr(13)
        SQL = SQL + "                 ICMSBASE," + Chr(13)
        SQL = SQL + "                 ICMSST," + Chr(13)
        SQL = SQL + "                 ICMSIsento," + Chr(13)
        SQL = SQL + "                 ICMSOutras," + Chr(13)
        SQL = SQL + "                 IPIBASE," + Chr(13)
        SQL = SQL + "                 IPIIsento," + Chr(13)
        SQL = SQL + "                 IPIOutras," + Chr(13)
        SQL = SQL + "                 IPICREDITO," + Chr(13)
        SQL = SQL + "                 TipoMovimento," + Chr(13)
        SQL = SQL + "                 IPIImposto," + Chr(13)
        SQL = SQL + "                 ICMSImposto," + Chr(13)
        SQL = SQL + "                 PISBASE," + Chr(13)
        SQL = SQL + "                 PIS," + Chr(13)
        SQL = SQL + "                 COFINSBASE," + Chr(13)
        SQL = SQL + "                 COFINS" + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
            If RegDenuncia = True Then
                SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
        Else
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        End If
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " " + MSqlStr(TipoMovimento) + "," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida")) + Chr(13)
        SQL = SQL + " GROUP BY " + MSqlStr(Registro) + "," + MSqlStr(TipoMovimento)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        PerSegFrete = 0
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSITEM (" + Chr(13)
        SQL = SQL + "               REGISTRO," + Chr(13)
        SQL = SQL + "               PRODUTO," + Chr(13)
        SQL = SQL + "               QUANTIDADE," + Chr(13)
        SQL = SQL + "               UNITARIO," + Chr(13)
        SQL = SQL + "               IPI," + Chr(13)
        SQL = SQL + "               ICMS," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               DESCONTO," + Chr(13)
        SQL = SQL + "               BASEIPI," + Chr(13)
        SQL = SQL + "               BASEICMS," + Chr(13)
        SQL = SQL + "               REDUCAO," + Chr(13)
        SQL = SQL + "               CUSTO," + Chr(13)
        SQL = SQL + "               ETIQUETA," + Chr(13)
        SQL = SQL + "               ESTOQUE," + Chr(13)
        SQL = SQL + "               DESPACES," + Chr(13)
        SQL = SQL + "               EMBALAGEM," + Chr(13)
        SQL = SQL + "               SEQUENCIA," + Chr(13)
        SQL = SQL + "               TOTAL," + Chr(13)
        SQL = SQL + "               DESCONTORAT," + Chr(13)
        SQL = SQL + "               DESCONTOPER," + Chr(13)
        SQL = SQL + "               PISBASE," + Chr(13)
        SQL = SQL + "               PIS," + Chr(13)
        SQL = SQL + "               COFINSBASE," + Chr(13)
        SQL = SQL + "               COFINS," + Chr(13)
        SQL = SQL + "               DECRETO," + Chr(13)
        SQL = SQL + "               BASEICMSST," + Chr(13)
        SQL = SQL + "               VALORICMSST" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
            If RegDenuncia = True Then
                SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
        Else
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        End If
        SQL = SQL + " P.Codigo," + Chr(13)                                  'PRODUTO
        SQL = SQL + " SUM(V.QUANTIDADE)," + Chr(13)                         'QUANTIDADE
        SQL = SQL + " SUM(V.TOTAL)/SUM(V.QUANTIDADE)," + Chr(13)            'UNITARIO
        SQL = SQL + " 0.00," + Chr(13)                                      'IPI
        SQL = SQL + " 0.00," + Chr(13)                                      'ICMS
        SQL = SQL + " SUM(V.TOTAL) *" + MSqlNum(PerSegFrete) + "," + Chr(13) 'SegFrete
        SQL = SQL + " 0," + Chr(13)                                         'DESCONTO
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEIPI
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEICMS
        SQL = SQL + " 0.00," + Chr(13)                                      'REDUCAO
        SQL = SQL + " 0.00," + Chr(13)                                      'CUSTO
        SQL = SQL + " 0.00," + Chr(13)                                      'ETIQUETA
        SQL = SQL + " 0.00," + Chr(13)                                      'ESTOQUE
        SQL = SQL + " 0.00," + Chr(13)                                      'DESPACES
        SQL = SQL + " 1," + Chr(13)                                         'EMBALAGEM
        SQL = SQL + " 0.00," + Chr(13)                                      'SEQUENCIA
        SQL = SQL + " SUM(V.TOTAL)," + Chr(13)                              'TOTAL
        SQL = SQL + " 0.00," + Chr(13)                                      'DESCONTORAT
        SQL = SQL + " 0.00," + Chr(13)                                      'DESCONTOPER
        SQL = SQL + " 0.00," + Chr(13)                                      'PISBASE
        SQL = SQL + " 0.00," + Chr(13)                                      'PIS
        SQL = SQL + " 0.00," + Chr(13)                                      'COFINSBASE
        SQL = SQL + " 0.00," + Chr(13)                                      'COFINS
        SQL = SQL + " '0000'," + Chr(13)                                    'DECRETO
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEICMSST
        SQL = SQL + " 0.00" + Chr(13)                                       'VALORICMSST
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + "  V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.Produto) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   V.Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida"))
        SQL = SQL + " AND   V.QUANTIDADE <> 0" + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
1000
        TblConsEstgems.MoveNext
    Wend
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Cartao()
    '****************************************************************************************************************************
    Sistema = "Cartão"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE CCCCartao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM CCCCartao " + Chr(13)
        SQL = SQL + "                    WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM CCCCartao"
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblConsCartao("Registro")) Then
        Registro = "000000"
    Else
        Registro = CStr(Val(TblConsCartao("Registro")))
    End If
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chave FROM " + CaminhoSistemaTerceiros + ".VI_SL_Cartao" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT TO_NUMBER(Cartao) FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        XTermometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_CARTAO" + Link + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT TO_NUMBER(Cartao) FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    SQL = SQL + " ORDER BY Emissao,Chave"
    '****************************************************************************************************************************
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    While Not (TblConsCartao.EOF)
        '************************************************************************************************************************
        XTermometro.Value = XTermometro.Value + 1: DoEvents
        '************************************************************************************************************************
        '*********************************************  C A R T A O  ************************************************************
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "#######")
        Operadora = TblConsCartao("Cod_Part")
        Chave = MVal(TblConsCartao("Chave"))
        Loja = PFormat(VinculoEmpresa(PFormat(CStr(TblConsCartao("Empresa")), "####"), "Emp"), "##")
        Emissao = TblConsCartao("Emissao")
        Vencimento = TblConsCartao("Vencimento")
        Recebimento = TblConsCartao("Pagamento")
        Valor = TblConsCartao("Valor")
        CHECKOUT = PFormat(TblConsCartao("Pdv"), "##")
        Entrada = TblWorkEmp("Data")
        '************************************************************************************************************************
        SQL = "INSERT INTO CccCartao (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Operadora," + Chr(13)
        SQL = SQL + "Cartao," + Chr(13)
        SQL = SQL + "Loja," + Chr(13)
        SQL = SQL + "Emissao," + Chr(13)
        SQL = SQL + "Vencimento," + Chr(13)
        SQL = SQL + "Recebimento," + Chr(13)
        SQL = SQL + "Valor," + Chr(13)
        SQL = SQL + "Observacao," + Chr(13)
        SQL = SQL + "CheckOut," + Chr(13)
        SQL = SQL + "Entrada," + Chr(13)
        SQL = SQL + "Liquido," + Chr(13)
        SQL = SQL + "TaxaS," + Chr(13)
        SQL = SQL + "TipoInclusao)"
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(Operadora) + "," + Chr(13)
        SQL = SQL + MSqlStr(CStr(Chave)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Loja) + "," + Chr(13)
        SQL = SQL + MsqlDat(Emissao) + "," + Chr(13)
        SQL = SQL + MsqlDat(Vencimento) + "," + Chr(13)
        SQL = SQL + MsqlDat(Recebimento) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("ImportaDO Sistema Superus") + "," + Chr(13)
        SQL = SQL + MSqlStr(CHECKOUT) + "," + Chr(13)
        SQL = SQL + MsqlDat(Entrada) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(0) + AspTip + ","
        SQL = SQL + MSqlStr("I") + Chr(13)
        SQL = SQL + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TblConsCartao.MoveNext
    Wend
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Inventario()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim RegDenuncia As Boolean
    '****************************************************************************************************************************
    Sistema = "Inventario Estoque"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE LivEstInvItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM LivEstInv " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + "                    WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + "                    AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE LivEstInv " + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
        Else
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        End If
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
    End If
    '******************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblLivEstInv("Registro")) Then
        Registro = EmpresaBase + "000000"
    Else
        Registro = CStr(Val(TblLivEstInv("Registro")))
    End If
    Set TblLivEstInv = Nothing
    '******************************************************************************************************
    '******************************************************************************************************
    If OpIncluirDenuncia.Value = True Or OpSomenteDenuncia.Value = True Then
        SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(vEmpDenunciaDes)
        Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEstInv("Registro")) Then
            RegistroDenuncia = CStr(vEmpDenunciaDes) + "000000"
        Else
            RegistroDenuncia = CStr(Val(TblLivEstInv("Registro")))
        End If
        Set TblLivEstInv = Nothing
    End If
    '******************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) AS TOTREG FROM (" + Chr(13)
        SQL = SQL + " SELECT chaveregistro FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
        If OpSomenteDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa = " + MSqlNum(vEmpDenunciaOrigem) + Chr(13)
        ElseIf OpIncluirDenuncia.Value = True Then
            SQL = SQL + " WHERE Empresa IN (" + MSqlNum(EmpresaOrigem) + "," + MSqlNum(vEmpDenunciaOrigem) + ")" + Chr(13)
        Else
            SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
        End If
        SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " GROUP BY ChaveRegistro" + Chr(13)
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
       TotReg# = TblLivEstInv("TOTREG")
    Else
       TotReg# = 0
    End If
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chaveregistro, Empresa, Data FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + " WHERE Empresa = " + MSqlNum(vEmpDenunciaOrigem) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + " WHERE Empresa IN (" + MSqlNum(EmpresaOrigem) + "," + MSqlNum(vEmpDenunciaOrigem) + ")" + Chr(13)
    Else
        SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    End If
    SQL = SQL + " AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TRIM(TO_CHAR(NVL(ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "                      NOT IN (" + Chr(13)
    SQL = SQL + "                              SELECT RegFiscal FROM LIVESTINV " + Chr(13)
    If OpSomenteDenuncia.Value = True Then
        SQL = SQL + "                                  WHERE Empresa = " + MSqlStr(vEmpDenunciaDes) + Chr(13)
    ElseIf OpIncluirDenuncia.Value = True Then
        SQL = SQL + " WHERE Empresa IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(vEmpDenunciaDes) + ")" + Chr(13)
    Else
        SQL = SQL + "                              WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    End If
    SQL = SQL + "                              AND   Data BETWEEN  " + MsqlDat(TxtDataIni) + " AND " + MsqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                              AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " GROUP BY Chaveregistro, Empresa, Data" + Chr(13)
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        XTermometro.Visible = True
        XTermometro.Min = 0
        XTermometro.Value = 0
        'XTermometro.Max = Registros
        XTermometro.Max = TotReg#
    Else
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Aw = 0
    While Not (TblLivEstInv.EOF)
        If Aw = TotReg# Then GoTo 1000
        RegFiscal = PFormat(TblLivEstInv("ChaveRegistro"), "##########")
        SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(VinculoEmpresa(CStr(TblLivEstInv("Empresa")), ""))
        SQL = SQL + " AND REGFISCAL = " + MSqlStr(RegFiscal) + Chr(13)
        Set TblLivEst = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEst("Registro")) Then
            '************************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents: Aw = Aw + 1
            '**********************************************************************************************
'            SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
'            SQL = SQL + " WHERE Empresa = " + MSqlStr(PFormat(VinculoEmpresa(PFormat(CStr(TblLivEstInv("Empresa")), "####"), "Emp"), "##"))
'            Set TblLivEst = AbreTabela.SqlSELECT(SQL)
'            If IsNull(TblLivEst("Registro")) Then
'                Registro = PFormat(VinculoEmpresa(PFormat(CStr(TblLivEstInv("Empresa")), "####"), "Emp"), "##") + "000000"
'            Else
'                Registro = CStr(Val(TblLivEst("Registro")))
'            End If
'            Set TblLivEst = Nothing
            '************************************************************************************************************************
            RegDenuncia = False
            If OpSomenteDenuncia = True Or OpIncluirDenuncia = True Then
                If PFormat(VinculoEmpresa(PFormat(CStr(TblLivEstInv("Empresa")), "####"), "Emp"), "##") = vEmpDenunciaDes Then
                    RegDenuncia = True
                    RegistroDenuncia = PFormat(RegistroDenuncia + 1, "########")
                Else
                    Registro = PFormat(Registro + 1, "########")
                End If
            Else
                Registro = PFormat(Registro + 1, "########")
            End If
            '************************************************************************************************************************
            '********************************************* CADASTRO 1 ***************************************************************
            '************************************************************************************************************************
            Data = Format(TblLivEstInv("Data"), "DD/MM/YYYY")
            'Empresa = PFormat(TblLivEstInv("Empresa"), "##")
            Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblLivEstInv("Empresa")), "####"), "Emp"), "##")
            Observacao = " INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblLivEstInv("ChaveRegistro"))
            'RegFiscal = PFormat(TblLivEstInv("ChaveRegistro"), "##########")
            GemsOk = ""
            '************************************************************************************************************************
            '********************************************* CADASTRO 1 ***************************************************************
            '************************************************************************************************************************
            SQL = "INSERT INTO LivEstInv(" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "Data," + Chr(13)
            SQL = SQL + "Empresa," + Chr(13)
            SQL = SQL + "Observacao," + Chr(13)
            SQL = SQL + "RegFiscal," + Chr(13)
            SQL = SQL + "GemsOK)" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + MsqlDat(Data) + "," + Chr(13)
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
            SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)
            SQL = SQL + MSqlStr(RegFiscal) + "," + Chr(13)
            SQL = SQL + MSqlStr(GemsOk) + Chr(13)
            SQL = SQL + " )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " LIVESTINVITEM (" + Chr(13)
            SQL = SQL + "                  REGISTRO," + Chr(13)
            SQL = SQL + "                  PRODUTO," + Chr(13)
            SQL = SQL + "                  QUANTIDADE," + Chr(13)
            SQL = SQL + "                  UNITARIO," + Chr(13)
            SQL = SQL + "                  TOTAL" + Chr(13)
            SQL = SQL + "                 )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                    SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " NVL(SUM(V.QUANTIDADE),0)  AS QUANTIDADE," + Chr(13)
            SQL = SQL + "'',"
            SQL = SQL + " NVL(SUM(V.TOTAL),0)  AS TOTAL" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + "  V,CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   TO_CHAR(V.CODIGO) = P.Referencia" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + " " + MSqlStr(RegistroDenuncia) + "," + Chr(13)
                Else
                    SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
                End If
            Else
                SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            End If
            SQL = SQL + " P.Codigo"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "UPDATE LIVESTINVITEM" + Chr(13)
            SQL = SQL + "SET UNITARIO = TOTAL / QUANTIDADE" + Chr(13)
            If OpSomenteDenuncia.Value = True Or OpIncluirDenuncia.Value = True Then
                If RegDenuncia = True Then
                    SQL = SQL + "WHERE REGISTRO = " + MSqlNum(RegistroDenuncia) + Chr(13)
                Else
                    SQL = SQL + "WHERE REGISTRO = " + MSqlNum(Registro) + Chr(13)
                End If
            Else
                SQL = SQL + "WHERE REGISTRO = " + MSqlNum(Registro) + Chr(13)
            End If
            SQL = SQL + "AND QUANTIDADE <> 0"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        TblLivEstInv.MoveNext
    Wend
1000
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Produtos()
    Screen.MousePointer = vbHourglass
    
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 200
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".SuperusProdutosTmp"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 5
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".SuperusProdutosAtualizaTmp"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    DoEvents
    '********************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".SuperusProdutosTmp AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " SUBSTR(Nome,1,38) Nome," + Chr(13)
    SQL = SQL + " Nome As NomeComplementar," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " CreditoPis," + Chr(13)
    SQL = SQL + " CreditoPisPer ," + Chr(13)
    SQL = SQL + " CreditoCofins ," + Chr(13)
    SQL = SQL + " CreditoCofinsPer," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Departamento," + Chr(13)
    SQL = SQL + " Decreto," + Chr(13)
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " SituacaoFe," + Chr(13)
    SQL = SQL + " SintegraIcm," + Chr(13)
    SQL = SQL + " SintegraReducao," + Chr(13)
    SQL = SQL + " SintegraIpi," + Chr(13)
    SQL = SQL + " Ncm," + Chr(13)
    SQL = SQL + " Ean ," + Chr(13)
    SQL = SQL + " Dum14 ," + Chr(13)
    SQL = SQL + " Setor ," + Chr(13)
    SQL = SQL + " Ex_Ipi," + Chr(13)
    SQL = SQL + " TipoItem," + Chr(13)
    SQL = SQL + " CodTipoProduto," + Chr(13)
    SQL = SQL + " TipoProduto," + Chr(13)
    SQL = SQL + " Cest" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + CaminhoSistemaTerceiros + ".Vi_SL_Produtos" + Link + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " SUBSTR(Nome,1,38) Nome," + Chr(13)
    SQL = SQL + " NomeComplementar," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " CreditoPis," + Chr(13)
    SQL = SQL + " CreditoPisPer ," + Chr(13)
    SQL = SQL + " CreditoCofins ," + Chr(13)
    SQL = SQL + " CreditoCofinsPer," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Departamento," + Chr(13)
    SQL = SQL + " Decreto," + Chr(13)
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " SituacaoFe," + Chr(13)
    SQL = SQL + " SintegraIcm," + Chr(13)
    SQL = SQL + " SintegraReducao," + Chr(13)
    SQL = SQL + " SintegraIpi," + Chr(13)
    SQL = SQL + " Dip," + Chr(13)
    SQL = SQL + " Ean ," + Chr(13)
    SQL = SQL + " Dum14 ," + Chr(13)
    SQL = SQL + " Setor ," + Chr(13)
    SQL = SQL + " Exipi," + Chr(13)
    SQL = SQL + " Atividade," + Chr(13)
    SQL = SQL + " CodTipoProduto," + Chr(13)
    SQL = SQL + " TipoProduto," + Chr(13)
    SQL = SQL + " Cest" + Chr(13)
    SQL = SQL + " FROM CadProduto"
    SQL = SQL + " Registros " + Chr(13)
    SQL = SQL + " WHERE EXISTS " + Chr(13)
    SQL = SQL + "(SELECT 1 FROM " + CaminhoSistemaTerceiros + ".Produtos_Ean" + Link + "  E " + Chr(13)
    SQL = SQL + " WHERE E.Codigo=Registros.Referencia And E.VendaPadrao = 'S' AND ROWNUM=1) "
    '******************************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 50
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SUPERUSProdutosTMP_Cod ON " + UsuarioOracle + ".SUPERUSProdutosTMP (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 55
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SUPERUSProdutosTMP_Ref ON " + UsuarioOracle + ".SUPERUSProdutosTMP (Referencia) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 60
    '******************************************************************************************************************************************
    SQL = "UPDATE " + UsuarioOracle + ".SUPERUSProdutosTMP A SET " + Chr(13)
    SQL = SQL + "Codigo = NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 65
    '******************************************************************************************************************************************
    SQL = "UPDATE " + UsuarioOracle + ".SUPERUSProdutosTMP A SET " + Chr(13)
    SQL = SQL + "A.Codigo =" + Chr(13)
    SQL = SQL + "          (SELECT " + Chr(13)
    SQL = SQL + "           B.Codigo" + Chr(13)
    SQL = SQL + "           FROM CadProduto B" + Chr(13)
    SQL = SQL + "           WHERE A.Referencia = B.Referencia" + Chr(13)
    SQL = SQL + "          )"
    SQL = SQL + " WHERE EXISTS (SELECT 1 FROM CadProduto B " + Chr(13)
    SQL = SQL + "               WHERE A.Referencia = B.Referencia" + Chr(13)
    SQL = SQL + "               )"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 75
    '******************************************************************************************************************************************
    SQL = "UPDATE " + UsuarioOracle + ".SuperusProdutosTmp SET " + Chr(13)
    SQL = SQL + " Codigo = SUBSTR(LPAD(Referencia,6,'0'),1,5)||'-'||SUBSTR(LPAD(Referencia,6,'0'),6,1)" + Chr(13)
    SQL = SQL + " WHERE   Codigo IS NULL" + Chr(13)
    SQL = SQL + " AND     Referencia <=999999" + Chr(13)
    SQL = SQL + " AND     Referencia NOT IN (SELECT Referencia FROM Cadproduto)" + Chr(13)
    SQL = SQL + " AND     SUBSTR(LPAD(Referencia,6,'0'),1,5)||'-'||SUBSTR(LPAD(Referencia,6,'0'),6,1)  NOT IN (SELECT Codigo FROM Cadproduto)"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 80
    '******************************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM " + UsuarioOracle + ".SuperusProdutosTmp "
    SQL = SQL + " WHERE Codigo IS NULL"
    Set TblQtd = AbreTabela.SqlSELECT(SQL)
    QtdItem = TblQtd(0)
    Set TblQtd = AbreTabela.SqlSELECT(SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 85
    '******************************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".SuperusProdutosRefTmp "
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 90
    '******************************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".SuperusProdutosRefTmp AS " + Chr(13)
    SQL = SQL + " SELECT SUBSTR(Codigo,1,5)||'-'||SUBSTR(Codigo,6,1) AS Codigo" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT Codigo" + Chr(13)
    SQL = SQL + "       FROM (" + Chr(13)
    SQL = SQL + "             (SELECT Registro AS Codigo FROM RegistroPadrao" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "              SELECT REPLACE(Codigo,'-','') FROM  " + UsuarioOracle + ".SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + "             MINUS" + Chr(13)
    SQL = SQL + "             SELECT REPLACE(Codigo,'-','') FROM CadProduto" + Chr(13)
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + "       ORDER BY Codigo DESC" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " WHERE ROWNUM <=" + CStr(QtdItem)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 100
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefTmp_Cod ON " + UsuarioOracle + ".SuperusProdutosRefTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 105
    '******************************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".SuperusProdutosRefSeqTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 110
    '******************************************************************************************************************************************
    SQL = " CREATE TABLE  " + UsuarioOracle + ".SuperusProdutosRefSeqTmp AS" + Chr(13)
    SQL = SQL + " SELECT A.Codigo,B.Referencia" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     (SELECT ROWNUM AS Linha,Codigo FROM " + UsuarioOracle + ".SuperusProdutosRefTmp) A," + Chr(13)
    SQL = SQL + "     (SELECT ROWNUM AS Linha,Referencia FROM " + UsuarioOracle + ".SuperusProdutosTmp WHERE Codigo IS NULL) B" + Chr(13)
    SQL = SQL + " WHERE A.Linha=B.Linha"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 115
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefSeqTmp_Cod ON " + UsuarioOracle + ".SuperusProdutosRefSeqTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 120
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefSeqTmp_Ref ON " + UsuarioOracle + ".SuperusProdutosRefSeqTmp (Referencia) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 125
    '******************************************************************************************************************************************
    SQL = " UPDATE  " + UsuarioOracle + ".SuperusProdutosTmp C SET" + Chr(13)
    SQL = SQL + " C.Codigo = (SELECT Codigo D" + Chr(13)
    SQL = SQL + "             FROM " + UsuarioOracle + ".SuperusProdutosRefSeqTmp D" + Chr(13)
    SQL = SQL + "             WHERE C.Referencia=D.Referencia" + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "               FROM " + UsuarioOracle + ".SuperusProdutosRefSeqTmp D" + Chr(13)
    SQL = SQL + "               WHERE C.Referencia=D.Referencia" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 135
    '******************************************************************************************************************************************
    SQL = "INSERT INTO CadProduto A (" + Chr(13)
    SQL = SQL + "A.Codigo," + Chr(13)
    SQL = SQL + "A.Referencia," + Chr(13)
    SQL = SQL + "A.Nome," + Chr(13)
    SQL = SQL + "A.NomeComplementar," + Chr(13)
    SQL = SQL + "A.Unidade," + Chr(13)
    SQL = SQL + "A.CreditoPis," + Chr(13)
    SQL = SQL + "A.CreditoPisPer," + Chr(13)
    SQL = SQL + "A.CreditoCofins," + Chr(13)
    SQL = SQL + "A.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "A.NatRec," + Chr(13)
    SQL = SQL + "A.Grupo," + Chr(13)
    SQL = SQL + "A.Departamento," + Chr(13)
    SQL = SQL + "A.Decreto," + Chr(13)
    SQL = SQL + "A.Situacao," + Chr(13)
    SQL = SQL + "A.SituacaoFe," + Chr(13)
    SQL = SQL + "A.SintegraIcm," + Chr(13)
    SQL = SQL + "A.SintegraReducao," + Chr(13)
    SQL = SQL + "A.SintegraIpi," + Chr(13)
    SQL = SQL + "A.Dip," + Chr(13)
    SQL = SQL + "A.Ean," + Chr(13)
    SQL = SQL + "A.Dum14," + Chr(13)
    SQL = SQL + "A.Setor," + Chr(13)
    SQL = SQL + "A.ExIpi," + Chr(13)
    SQL = SQL + "A.Atividade," + Chr(13)
    SQL = SQL + "A.CodTipoProduto," + Chr(13)
    SQL = SQL + "A.TipoProduto," + Chr(13)
    SQL = SQL + "A.Cest)" + Chr(13)
    SQL = SQL + "SELECT" + Chr(13)
    SQL = SQL + "B.Codigo," + Chr(13)
    SQL = SQL + "B.Referencia," + Chr(13)
    SQL = SQL + "B.Nome," + Chr(13)
    SQL = SQL + "B.NomeComplementar," + Chr(13)
    SQL = SQL + "B.Unidade," + Chr(13)
    SQL = SQL + "B.CreditoPis," + Chr(13)
    SQL = SQL + "B.CreditoPisPer," + Chr(13)
    SQL = SQL + "B.CreditoCofins," + Chr(13)
    SQL = SQL + "B.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "B.NatRec," + Chr(13)
    SQL = SQL + "B.Grupo," + Chr(13)
    SQL = SQL + "B.Departamento," + Chr(13)
    SQL = SQL + "B.Decreto," + Chr(13)
    SQL = SQL + "B.Situacao," + Chr(13)
    SQL = SQL + "B.SituacaoFe," + Chr(13)
    SQL = SQL + "B.SintegraIcm," + Chr(13)
    SQL = SQL + "B.SintegraReducao," + Chr(13)
    SQL = SQL + "B.SintegraIpi," + Chr(13)
    SQL = SQL + "TRIM (B.Ncm) AS Dip," + Chr(13)
    SQL = SQL + "B.Ean," + Chr(13)
    SQL = SQL + "B.Dum14," + Chr(13)
    SQL = SQL + "B.Setor, " + Chr(13)
    SQL = SQL + "B.Ex_Ipi," + Chr(13)
    SQL = SQL + "B.TipoItem," + Chr(13)
    SQL = SQL + "B.CodTipoProduto," + Chr(13)
    SQL = SQL + "B.TipoProduto," + Chr(13)
    SQL = SQL + "B.Cest" + Chr(13)
    SQL = SQL + "FROM " + UsuarioOracle + ".SuperusProdutosTmp B" + Chr(13)
    SQL = SQL + "WHERE (B.Codigo) IN (SELECT B.Codigo" + Chr(13)
    SQL = SQL + "FROM " + UsuarioOracle + ".SuperusProdutosTmp B" + Chr(13)
    SQL = SQL + "MINUS" + Chr(13)
    SQL = SQL + "SELECT  A.Codigo FROM CadProduto A)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 150
    '******************************************************************************************************************************************
    SQL = "DROP  TABLE " + UsuarioOracle + ".SuperusProdutosAtualizaTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".SuperusProdutosAtualizaTmp AS " + Chr(13)
    SQL = SQL + "SELECT " + Chr(13)
    SQL = SQL + "A.Codigo," + Chr(13)
    SQL = SQL + "A.Referencia," + Chr(13)
    SQL = SQL + "A.Nome," + Chr(13)
    SQL = SQL + "A.NomeComplementar," + Chr(13)
    SQL = SQL + "A.Unidade," + Chr(13)
    SQL = SQL + "A.CreditoPis," + Chr(13)
    SQL = SQL + "A.CreditoPisPer," + Chr(13)
    SQL = SQL + "A.CreditoCofins," + Chr(13)
    SQL = SQL + "A.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "A.NatRec," + Chr(13)
    SQL = SQL + "A.Grupo," + Chr(13)
    SQL = SQL + "A.Departamento," + Chr(13)
    SQL = SQL + "A.Decreto," + Chr(13)
    SQL = SQL + "A.Situacao," + Chr(13)
    SQL = SQL + "A.SituacaoFe," + Chr(13)
    SQL = SQL + "A.SintegraIcm," + Chr(13)
    SQL = SQL + "A.SintegraReducao," + Chr(13)
    SQL = SQL + "A.SintegraIpi," + Chr(13)
    SQL = SQL + "TRIM (A.Ncm) As Dip," + Chr(13)
    SQL = SQL + "A.Ean," + Chr(13)
    SQL = SQL + "A.Dum14," + Chr(13)
    SQL = SQL + "A.Setor," + Chr(13)
    SQL = SQL + "A.Ex_Ipi," + Chr(13)
    SQL = SQL + "A.TipoItem," + Chr(13)
    SQL = SQL + "A.CodTipoProduto," + Chr(13)
    SQL = SQL + "A.TipoProduto," + Chr(13)
    SQL = SQL + "A.Cest" + Chr(13)
    SQL = SQL + "FROM " + UsuarioOracle + ".SuperusProdutosTmp A" + Chr(13)
    SQL = SQL + "MINUS" + Chr(13)
    SQL = SQL + "SELECT" + Chr(13)
    SQL = SQL + "B.Codigo," + Chr(13)
    SQL = SQL + "B.Referencia," + Chr(13)
    SQL = SQL + "B.Nome," + Chr(13)
    SQL = SQL + "B.NomeComplementar," + Chr(13)
    SQL = SQL + "B.Unidade," + Chr(13)
    SQL = SQL + "B.CreditoPis," + Chr(13)
    SQL = SQL + "B.CreditoPisPer," + Chr(13)
    SQL = SQL + "B.CreditoCofins," + Chr(13)
    SQL = SQL + "B.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "B.NatRec," + Chr(13)
    SQL = SQL + "B.Grupo," + Chr(13)
    SQL = SQL + "B.Departamento," + Chr(13)
    SQL = SQL + "B.Decreto," + Chr(13)
    SQL = SQL + "B.Situacao," + Chr(13)
    SQL = SQL + "B.SituacaoFe," + Chr(13)
    SQL = SQL + "B.SintegraIcm," + Chr(13)
    SQL = SQL + "B.SintegraReducao," + Chr(13)
    SQL = SQL + "B.SintegraIpi," + Chr(13)
    SQL = SQL + "B.Dip," + Chr(13)
    SQL = SQL + "B.Ean," + Chr(13)
    SQL = SQL + "B.Dum14," + Chr(13)
    SQL = SQL + "B.Setor," + Chr(13)
    SQL = SQL + "B.ExIpi," + Chr(13)
    SQL = SQL + "B.Atividade," + Chr(13)
    SQL = SQL + "B.CodTipoProduto," + Chr(13)
    SQL = SQL + "B.TipoProduto," + Chr(13)
    SQL = SQL + "B.Cest" + Chr(13)
    SQL = SQL + "FROM CadProduto B" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosAtualIzaTmp_Cod ON " + UsuarioOracle + ".SuperusProdutosAtualIzaTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosAtualIzaTmp_Ref ON " + UsuarioOracle + ".SuperusProdutosAtualIzaTmp (Referencia) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 160
    '******************************************************************************************************************************************
    SQL = "UPDATE CadProduto A SET (" + Chr(13)
    SQL = SQL + "A.Codigo," + Chr(13)
    SQL = SQL + "A.Referencia," + Chr(13)
    SQL = SQL + "A.Nome," + Chr(13)
    SQL = SQL + "A.NomeComplementar," + Chr(13)
    SQL = SQL + "A.Unidade," + Chr(13)
    SQL = SQL + "A.CreditoPis," + Chr(13)
    SQL = SQL + "A.CreditoPisPer," + Chr(13)
    SQL = SQL + "A.CreditoCofins," + Chr(13)
    SQL = SQL + "A.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "A.NatRec," + Chr(13)
    SQL = SQL + "A.Grupo," + Chr(13)
    SQL = SQL + "A.Departamento," + Chr(13)
    SQL = SQL + "A.Decreto," + Chr(13)
    SQL = SQL + "A.Situacao," + Chr(13)
    SQL = SQL + "A.SituacaoFe," + Chr(13)
    SQL = SQL + "A.SintegraIcm," + Chr(13)
    SQL = SQL + "A.SintegraReducao," + Chr(13)
    SQL = SQL + "A.SintegraIpi," + Chr(13)
    SQL = SQL + "A.Dip," + Chr(13)
    SQL = SQL + "A.Ean," + Chr(13)
    SQL = SQL + "A.Dum14," + Chr(13)
    SQL = SQL + "A.Setor," + Chr(13)
    SQL = SQL + "A.ExIpi," + Chr(13)
    SQL = SQL + "A.Atividade," + Chr(13)
    SQL = SQL + "A.CodTipoProduto," + Chr(13)
    SQL = SQL + "A.TipoProduto," + Chr(13)
    SQL = SQL + "A.Cest) =" + Chr(13)
    SQL = SQL + "(SELECT " + Chr(13)
    SQL = SQL + "B.Codigo," + Chr(13)
    SQL = SQL + "B.Referencia," + Chr(13)
    SQL = SQL + "SUBSTR(B.Nome,1,40) Nome," + Chr(13)
    SQL = SQL + "B.NomeComplementar," + Chr(13)
    SQL = SQL + "B.Unidade," + Chr(13)
    SQL = SQL + "B.CreditoPis," + Chr(13)
    SQL = SQL + "B.CreditoPisPer," + Chr(13)
    SQL = SQL + "B.CreditoCofins," + Chr(13)
    SQL = SQL + "B.CreditoCofinsPer," + Chr(13)
    SQL = SQL + "B.NatRec," + Chr(13)
    SQL = SQL + "B.Grupo," + Chr(13)
    SQL = SQL + "B.Departamento," + Chr(13)
    SQL = SQL + "B.Decreto," + Chr(13)
    SQL = SQL + "B.Situacao," + Chr(13)
    SQL = SQL + "B.SituacaoFe," + Chr(13)
    SQL = SQL + "B.SintegraIcm," + Chr(13)
    SQL = SQL + "B.SintegraReducao," + Chr(13)
    SQL = SQL + "B.SintegraIpi," + Chr(13)
    SQL = SQL + "TRIM(B.Dip) As Dip," + Chr(13)
    SQL = SQL + "B.Ean," + Chr(13)
    SQL = SQL + "B.Dum14," + Chr(13)
    SQL = SQL + "B.Setor," + Chr(13)
    SQL = SQL + "B.Ex_Ipi," + Chr(13)
    SQL = SQL + "B.TipoItem," + Chr(13)
    SQL = SQL + "B.CodTipoProduto," + Chr(13)
    SQL = SQL + "B.TipoProduto," + Chr(13)
    SQL = SQL + "B.Cest" + Chr(13)
    SQL = SQL + "FROM " + UsuarioOracle + ".SuperusProdutosAtualizaTmp B" + Chr(13)
    SQL = SQL + " WHERE A.Referencia = B.Referencia)" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1 FROM " + UsuarioOracle + ".SuperusProdutosAtualizaTmp B " + Chr(13)
    SQL = SQL + "               WHERE A.Referencia = B.Referencia" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Termometro.Value = 200
    '******************************************************************************************************************************************
    Termometro.Visible = False
    '******************************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Public Function VinculoEmpresa(pEmpresa As String, pOpcao As String) As Variant
    VinculoEmpresa = 0
    If pOpcao = "Origem" Then
        Sqlf = "SELECT Empresa FROM VinculoEmpresa" + Chr(13)
        Sqlf = Sqlf + " WHERE Codigo = " + MSqlStr(pEmpresa)
        Set TblConsFun = AbreTabela.SqlSELECT(Sqlf)
        If TblConsFun.EOF Then
            VinculoEmpresa = 0
            Exit Function
        End If
        VinculoEmpresa = MVal(TblConsFun("Empresa"))
        Set TblConsFun = Nothing
        Exit Function
    Else
        Sqlf = "SELECT Codigo FROM VinculoEmpresa" + Chr(13)
        Sqlf = Sqlf + " WHERE Empresa = " + MSqlNum(pEmpresa)
        Set TblConsFun = AbreTabela.SqlSELECT(Sqlf)
        If TblConsFun.EOF Then
            VinculoEmpresa = 0
            Exit Function
        End If
        VinculoEmpresa = TblConsFun("Codigo")
        Set TblConsFun = Nothing
        Exit Function
    End If
    '****************************************************************************************************************************
End Function
Private Sub ListaEmpresa_Click()
    Dim OpcaoImport As Integer
    Dim Mod1 As String
    Screen.MousePointer = vbHourglass
    OpcaoImport = 0
    Mod1 = ""
    If ChkTipo(1).Value = 1 Then
        Mod1 = "'E'"
        OpcaoImport = OpcaoImport + 1
    End If
    If (ChkTipo(2).Value = 1 Or ChkTipo(3).Value = 1) Then
        If OpcaoImport <> 0 Then Mod1 = Mod1 + ","
        Mod1 = Mod1 + "'S'"
        OpcaoImport = OpcaoImport + 1
    End If
    If (ChkTipo(4).Value = 1 Or ChkTipo(6).Value = 1) Then
        If OpcaoImport <> 0 Then Mod1 = Mod1 + ","
        Mod1 = Mod1 + "'M'"
        OpcaoImport = OpcaoImport + 1
    End If
    If Mod1 <> "" Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MsqlDat(MDataPri(TxtDataIni)) + " AND " + MsqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 If OpcaoImport <> 0 Then
                    SQL = SQL + " AND (Modulo IN (" + Mod1 + ")) " + Chr(13)
                 End If
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If TblCons(0) <> 0 Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa Marcada !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     Set TblCons = Nothing
                     ListaEmpresa.Selected(Emp) = False
                 End If
            End If
        Next Emp
    End If
    If ListaEmpresa.ListIndex >= 0 Then
        If ListaEmpresa.Selected(ListaEmpresa.ListIndex) = False Then
           LimpaListaEmpresa
        End If
    End If
    If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
      CmdOk.Enabled = False
      CmdExcluir.Enabled = False
    End If
    TestaChk
    Screen.MousePointer = 0
End Sub
Private Sub LimpaListaEmpresa()
1000
    For A = 0 To ListaChave.ListCount - 1
        If MVal(Left(ListaChave.List(A), 2)) = MVal(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) Then
           ListaChave.RemoveItem (A)
           GoTo 1000
        End If
    Next A
End Sub
Private Sub VerificaInconsistencia()
        Titulo = Me.Caption
        Me.Caption = "AGUARDE ANALISANDO... ": DoEvents
        Screen.MousePointer = vbHourglass
        Arq = PastaLinner + "INCONSISTENCIA_CADASTRO.TXT"
        Open Arq For Output As #1
        '----------------------------------------------------------------------------
        Print #1, "INCONSISTÊNCIAS... "
        Print #1,
        Print #1, "PARA CADA BLOCO EXISTE A DESCRIÇÃO DA OCORRÊNCIA, VERIFIQUE !!!"
        Print #1,
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        ' ROTINA DESTINATARIO E FORNECEDOR
        ' CNPJ/CPF VAZIO
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE D.CnpjCpf IS NULL" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        F.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE CnpjCpf IS NULL" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CnpjCpf" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        CNPJ/CPF                        "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(TblCons("CodSuperus") + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CnpjCpf") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CNPJ/CPF INCONSISTÊNTE, EM BRANCO.                "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CNPJ/CPF FORA DO FORMATO OU INCOERENTE
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.CnpjCpf = '00.000.000/0000-00' OR D.CnpjCpf = '000.000.000-00' OR" + Chr(13)
        SQL = SQL + "        D.CnpjCpf = '..-' OR D.CnpjCpf = '../-')" + Chr(13)
        SQL = SQL + "    AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "    AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        F.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (F.CnpjCpf = '00.000.000/0000-00' OR F.CnpjCpf = '000.000.000-00' OR" + Chr(13)
        SQL = SQL + "        F.CnpjCpf = '..-' OR F.CnpjCpf = '../-')" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CnpjCpf" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        CNPJ/CPF                        "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CnpjCpf") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CNPJ/CPF INCONSISTÊNTE, ZERADO OU EM BRANCO.      "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' IE/RG VAZIO OU ZERADO
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "   C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "   D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "   COALESCE(D.IERG, 'EM BRANCO') AS IERG" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.IERG IS NULL OR D.IERG = '0')" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.IERG" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        COALESCE(F.IERG, 'EM BRANCO') AS IERG" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE (F.IERG IS NULL OR F.IERG = '0')" + Chr(13)
        SQL = SQL + "    AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "    AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.IERG" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        IE                              "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("IERG") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA IE INCONSISTÊNTE, ZERADO OU EM BRANCO.            "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodPais VAZIO OU ZERADO, CASO EXTERIOR IGNORE ESTA ADVERTENCIA
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  COALESCE(D.CodPais,'EM BRANCO') AS CodPais" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.CodPais IS NULL OR D.CodPais = 0)" + Chr(13)
        SQL = SQL + "   AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + "   GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "            C.Pessoas," + Chr(13)
        SQL = SQL + "            D.Nome," + Chr(13)
        SQL = SQL + "            D.CodPais" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        COALESCE(F.CodPais, 'EM BRANCO') AS CodPais" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE (F.CodPais IS NULL" + Chr(13)
        SQL = SQL + "         OR F.CodPais = 0)" + Chr(13)
        SQL = SQL + "    AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "    AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País                     "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS INCONSISTÊNTE, ZERADO OU EM BRANCO.   "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodPais BRASIL, SEM CodMunicipio
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais AS CodPais," + Chr(13)
        SQL = SQL + "  COALESCE(D.CodMunicipio, 'EM BRANCO') AS Municipio" + Chr(13)
        SQL = SQL + "  FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "       CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (CodMunicipio = 0 Or CodMunicipio IS NULL)" + Chr(13)
        SQL = SQL + "   AND CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        COALESCE(F.CodMunicipio, 'EM BRANCO') AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (F.CodMunicipio = 0 Or F.CodMunicipio IS NULL)" + Chr(13)
        SQL = SQL + "   AND F.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município        "
            Print #1, "---------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO ZERADO OU EM BRANCO."
            Print #1, "---------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodMunicipio FORA DA SEQUENCIA CORRETA
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome         AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "  D.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas      C" + Chr(13)
        SQL = SQL + " WHERE LENGTH(D.CodMunicipio) <> 7" + Chr(13)
        SQL = SQL + "   AND D.CodMunicipio <> 0" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        F.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE LENGTH(F.CodMunicipio) <> 7" + Chr(13)
        SQL = SQL + "    AND F.CodMunicipio <> 0" + Chr(13)
        SQL = SQL + "    AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "    AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município    "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO INCORRETO.      "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodMunicipio BRASIL INCOERENTE
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome         AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "  D.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE D.CodMunicipio = '9999999'" + Chr(13)
        SQL = SQL + "   AND D.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        F.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE F.CodMunicipio = '9999999'" + Chr(13)
        SQL = SQL + "   AND F.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 10000" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município    "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO PARA EXTERIOR.  "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' Ecf
        ' Modelo NULL
        '*********************************************************************************************************************
        SQL = " SELECT Empresa," + Chr(13)
        SQL = SQL + "  Ecf," + Chr(13)
        SQL = SQL + "  COALESCE(Modelo, 'EM BRANCO') AS Modelo" + Chr(13)
        SQL = SQL + " FROM LivEcf" + Chr(13)
        SQL = SQL + " WHERE Modelo IS NULL" + Chr(13)
        SQL = SQL + " AND TO_NUMBER(Ecf) IN (SELECT DISTINCT Pdv FROM " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + ")" + Chr(13)
        SQL = SQL + " AND ROWNUM <= 10000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Empresa   ECF   Modelo                                                       "
            Print #1, "-----------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(TblCons("Ecf") + Space(6), 6);
                Print #1, Left(TblCons("Modelo") + Space(51), 51)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE ECF(S) ACIMA CONSTA MODELO EM BRANCO.   "
            Print #1, "-----------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' Produto
        ' NatRec NULL
        '*********************************************************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + " SELECT Codigo," + Chr(13)
        SQL = SQL + "        Referencia," + Chr(13)
        SQL = SQL + "        Nome," + Chr(13)
        SQL = SQL + "        COALESCE(NatRec,'EM BRANCO') AS NatRec" + Chr(13)
        SQL = SQL + "   FROM CadProduto" + Chr(13)
        SQL = SQL + "  WHERE (NatRec = 0" + Chr(13)
        SQL = SQL + "     OR NatRec IS NULL)" + Chr(13)
        SQL = SQL + "    AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + ")" + Chr(13)
        SQL = SQL + "  UNION" + Chr(13)
        SQL = SQL + " SELECT Codigo," + Chr(13)
        SQL = SQL + "        Referencia," + Chr(13)
        SQL = SQL + "        Nome," + Chr(13)
        SQL = SQL + "        'EM BRANCO' As NatRec" + Chr(13)
        SQL = SQL + "   FROM CadProduto" + Chr(13)
        SQL = SQL + "  WHERE Codigo NOT IN (SELECT DISTINCT Produto FROM CadProdutoNatRec)" + Chr(13)
        SQL = SQL + "    AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + "))" + Chr(13)
        SQL = SQL + " WHERE ROWNUM <= 10000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Produto_Linner   Produto_Superus   Nome                                              NatRec   "
            Print #1, "----------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Codigo") + Space(17), 17);
                Print #1, Left(TblCons("Referencia") + Space(18), 18);
                Print #1, Left(TblCons("Nome") + Space(50), 50);
                Print #1, Left(TblCons("NatRec") + Space(9), 9)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) ACIMA CONSTA PRODUTO(S) COM NATREC EM BRANCO.               "
            Print #1, "----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' COM NCM NULL OU ZERADO
        '*********************************************************************************************************************
        SQL = " SELECT Codigo," + Chr(13)
        SQL = SQL + "  Referencia," + Chr(13)
        SQL = SQL + "  Nome," + Chr(13)
        SQL = SQL + "  COALESCE(Dip,'EM BRANCO') AS Dip" + Chr(13)
        SQL = SQL + " FROM CadProduto" + Chr(13)
        SQL = SQL + " WHERE (Dip IS NULL" + Chr(13)
        SQL = SQL + " OR Dip = 0)" + Chr(13)
        SQL = SQL + " AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + ")" + Chr(13)
        SQL = SQL + " AND ROWNUM <= 10000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Produto_Linner   Produto_Superus   Nome                                              NCM            "
            Print #1, "----------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Codigo") + Space(17), 17);
                Print #1, Left(TblCons("Referencia") + Space(18), 18);
                Print #1, Left(TblCons("Nome") + Space(50), 50);
                Print #1, Left(TblCons("Dip") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) ACIMA CONSTA PRODUTO(S) COM NCM EM BRANCO OU ZERADO.              "
            Print #1, "----------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
        Print #1, "OBS: PARA CADA BLOCO DE OCORRÊNCIAS ACIMA, É LIMITADO A 20000 LINHA."
        Close
        Me.Caption = Titulo
        Screen.MousePointer = 0
        RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
        '*********************************************************************************************************************
End Sub
Private Sub CmdBlq_Click()
    FrmLivOperRxSuperusLib.Show
    Unload Me
End Sub
Private Sub CmdBlqSair_Click()
    FraBlock.Visible = False
End Sub
Private Sub CmdExcluir_Click()
    FrmLivOperRxSuperusExcluir.Show
    Unload Me
End Sub
Private Sub cmdLiberar_Click()
    FrmLivOperRxSuperusLib.Show
    Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
   LibUnLock
   ServerOk = ""
   Arq = "C:\Linner\CRIAUSER.SQL"
   If ArquivExiste(Arq) Then Kill Arq
End Sub

