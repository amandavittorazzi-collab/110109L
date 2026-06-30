VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadTipoMovimento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Tipo de Movimentos"
   ClientHeight    =   6375
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmCadTipoMovimento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   5985
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4450
         Left            =   570
         TabIndex        =   7
         Top             =   600
         Width           =   10100
         _ExtentX        =   17806
         _ExtentY        =   7858
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Contabilidade"
         TabPicture(0)   =   "FrmCadTipoMovimento.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraContabilidade"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Tipos Vínculados"
         TabPicture(1)   =   "FrmCadTipoMovimento.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraTipos"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Incidências"
         TabPicture(2)   =   "FrmCadTipoMovimento.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraIncidencia"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Sped/Reinf"
         TabPicture(3)   =   "FrmCadTipoMovimento.frx":035E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraSpedReinf"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         Begin VB.Frame FraSpedReinf 
            Height          =   4080
            Left            =   -74950
            TabIndex        =   179
            Top             =   330
            Width           =   10035
            Begin VB.ComboBox TxtReinf4020NatRend 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   270
               Left            =   2200
               Sorted          =   -1  'True
               TabIndex        =   187
               Top             =   2070
               Width           =   1515
            End
            Begin VB.TextBox TxtTelecomunicacao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2200
               MaxLength       =   1
               TabIndex        =   185
               ToolTipText     =   "Informe (J)uros  ou  (D)esconto   para ser aceito no Pagar"
               Top             =   1785
               Width           =   235
            End
            Begin VB.TextBox TxtEnergiaEletrica 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2200
               MaxLength       =   1
               TabIndex        =   181
               ToolTipText     =   "Desconto Dedutível na Base de Calculo Contábil das GEMS"
               Top             =   1215
               Width           =   235
            End
            Begin VB.TextBox TxtTransporte 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2200
               MaxLength       =   1
               TabIndex        =   183
               ToolTipText     =   "Desconto Dedutível apenas na Duplicata (Contas a Pagar)"
               Top             =   1500
               Width           =   235
            End
            Begin VB.Label LblReinf4020NatRend 
               AutoSize        =   -1  'True
               Caption         =   "&Nat.Rendimento (Reinf) :"
               Height          =   210
               Left            =   150
               TabIndex        =   186
               Top             =   2070
               Width           =   1755
            End
            Begin VB.Label Label33 
               AutoSize        =   -1  'True
               Caption         =   "&Telecomunicações :"
               Height          =   210
               Left            =   150
               TabIndex        =   184
               Top             =   1785
               Width           =   1440
            End
            Begin VB.Label Label34 
               AutoSize        =   -1  'True
               Caption         =   "Energia Elétrica/Agua/Gaz:"
               Height          =   210
               Left            =   150
               TabIndex        =   180
               Top             =   1215
               Width           =   1935
            End
            Begin VB.Label Label35 
               AutoSize        =   -1  'True
               Caption         =   "Transporte :"
               Height          =   210
               Left            =   150
               TabIndex        =   182
               Top             =   1500
               Width           =   885
            End
         End
         Begin VB.Frame FraIncidencia 
            Height          =   4080
            Left            =   -74950
            TabIndex        =   99
            Top             =   330
            Width           =   10035
            Begin VB.TextBox TxtDescDedutDupl 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   169
               ToolTipText     =   "Desconto Dedutível apenas na Duplicata (Contas a Pagar)"
               Top             =   1890
               Width           =   235
            End
            Begin VB.TextBox TxtDescDedut 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   204
               ToolTipText     =   "Desconto Dedutível na Base de Calculo Contábil das GEMS"
               Top             =   1605
               Width           =   235
            End
            Begin VB.TextBox TxtFidelidade 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   145
               Top             =   1845
               Width           =   235
            End
            Begin VB.TextBox TxtDocumentoEspecie 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   2
               TabIndex        =   147
               Top             =   2130
               Width           =   400
            End
            Begin VB.TextBox TxtDevolucao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   143
               Top             =   1560
               Width           =   235
            End
            Begin VB.TextBox TxtPagar 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   141
               Top             =   1275
               Width           =   235
            End
            Begin VB.TextBox TxtLivrosIcms 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   101
               Top             =   135
               Width           =   235
            End
            Begin VB.TextBox TxtLivrosipi 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   103
               Top             =   420
               Width           =   235
            End
            Begin VB.TextBox TxtLivrosdip 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   105
               Top             =   705
               Width           =   235
            End
            Begin VB.TextBox TxtLivrosps 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   107
               Top             =   990
               Width           =   235
            End
            Begin VB.TextBox TxtLivrosm3 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   109
               Top             =   1275
               Width           =   235
            End
            Begin VB.TextBox TxtCusto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   111
               Top             =   1560
               Width           =   235
            End
            Begin VB.TextBox TxtVista 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   113
               Top             =   1845
               Width           =   235
            End
            Begin VB.TextBox TxtPrazo 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   115
               Top             =   2130
               Width           =   235
            End
            Begin VB.TextBox TxtComissao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   117
               Top             =   2415
               Width           =   235
            End
            Begin VB.TextBox TxtReceber 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   121
               Top             =   2985
               Width           =   235
            End
            Begin VB.TextBox TxtFinanceiro 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   124
               ToolTipText     =   "Permitirá o Lançamento no Financeiro"
               Top             =   3270
               Width           =   235
            End
            Begin VB.TextBox TxtEstoquesaida 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   149
               Top             =   2415
               Width           =   235
            End
            Begin VB.TextBox TxtEstoqueentrada 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   151
               Top             =   2700
               Width           =   235
            End
            Begin VB.TextBox TxtEstoqueSaidaDv 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   191
               Top             =   2985
               Width           =   235
            End
            Begin VB.TextBox TxtEstoqueEntradaDv 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   154
               Top             =   3270
               Width           =   235
            End
            Begin VB.TextBox TxtOutra_1 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   10
               TabIndex        =   165
               Top             =   1035
               Width           =   1020
            End
            Begin VB.TextBox TxtOutra_2 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   160
               Top             =   135
               Width           =   235
            End
            Begin VB.TextBox TxtOutra_3 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   167
               Top             =   1320
               Width           =   235
            End
            Begin VB.TextBox TxtOutra_4 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   172
               Top             =   2460
               Width           =   235
            End
            Begin VB.TextBox TxtEmbalagemUnitaria 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   174
               Top             =   2745
               Width           =   235
            End
            Begin VB.TextBox TxtComissaoRemessa 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   119
               Top             =   2700
               Width           =   235
            End
            Begin VB.TextBox TxtCaixa 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   130
               ToolTipText     =   "Válido para o Fechamento de Caixa (Não será aceito no Boletim se não Marcado ou na Entrada e Saida)"
               Top             =   135
               Width           =   235
            End
            Begin VB.TextBox TxtBloqCompra 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   176
               ToolTipText     =   "Quando marcado na entrada será obrigatório ter Pedido e os Produtos e Custo do Pedido"
               Top             =   3030
               Width           =   235
            End
            Begin VB.TextBox TxtJurDesc 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   170
               ToolTipText     =   "Informe (J)uros  ou  (D)esconto   para ser aceito no Pagar"
               Top             =   2175
               Width           =   235
            End
            Begin VB.TextBox TxtFaturaCusto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   162
               ToolTipText     =   "Marcar para que o Faturamento seja a Custo Final-Atenção para devoluções que deverá pegar da ultima entrada"
               Top             =   420
               Width           =   235
            End
            Begin VB.TextBox TxtCaixaReceber 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   132
               ToolTipText     =   "Obrigatório a ter lançamentos na  Aba de Vendas a Prazo do Boletim"
               Top             =   420
               Width           =   235
            End
            Begin VB.TextBox TxtCaixaTransfBco 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   135
               ToolTipText     =   "Obrigatório informar Banco no Fechamento"
               Top             =   705
               Width           =   235
            End
            Begin VB.TextBox TxtBonificacao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   178
               ToolTipText     =   "Quando marcado na entrada será estornado o custo ..."
               Top             =   3315
               Width           =   235
            End
            Begin VB.TextBox TxtCaixaTransfBcoDef 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6135
               MaxLength       =   3
               TabIndex        =   136
               ToolTipText     =   "Banco Padrão-qdo.Branco aceitará qq um dif.do Cod.100 "
               Top             =   705
               Width           =   555
            End
            Begin VB.TextBox TxtCaixaTransfDif 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   138
               ToolTipText     =   "Aceitará estorno através de vale (Trocas de Ch x Dn)-Gerencial "
               Top             =   990
               Width           =   235
            End
            Begin VB.TextBox TxtCaixaPosNeg 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6135
               MaxLength       =   1
               TabIndex        =   133
               ToolTipText     =   "Informe (E)ntrada ou ( S)aída  para obrigar no Boletim,caso não informado aceitará ambos"
               Top             =   420
               Width           =   235
            End
            Begin VB.HScrollBar HScroll1 
               Height          =   30
               Left            =   5895
               TabIndex        =   203
               Top             =   330
               Width           =   30
            End
            Begin VB.TextBox TxtCxPgto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   126
               ToolTipText     =   "Marcar para os Tipos que a despesas (C)  é lançada diretamente s/processo de pagamento-Pagamentos Futuros"
               Top             =   3555
               Width           =   235
            End
            Begin VB.TextBox TxtCaixaEstorno 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6135
               MaxLength       =   1
               TabIndex        =   139
               ToolTipText     =   "Estorno de Valores da Matriz no Boletim da Filial-Filial não Excluirá "
               Top             =   990
               Width           =   235
            End
            Begin VB.TextBox TxtCxRecbto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2790
               MaxLength       =   1
               TabIndex        =   128
               ToolTipText     =   "Marcar para os Tipos que o Recebimentos (D)  é lançada diretamente s/notas e/ou Boletos de recebimento-Recebimentos Futuros"
               Top             =   3825
               Width           =   235
            End
            Begin VB.TextBox TxtDocumentoEspecieRec 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   3030
               MaxLength       =   2
               TabIndex        =   122
               ToolTipText     =   "Informar a espécie Default para os documentos vinculados"
               Top             =   2985
               Width           =   400
            End
            Begin VB.TextBox TxtEstoqueFat 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   156
               ToolTipText     =   "Analisar Estoque quando estiver Digitando Pedidos"
               Top             =   3570
               Width           =   235
            End
            Begin VB.TextBox TxtAjustaPrecoGems 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5895
               MaxLength       =   1
               TabIndex        =   158
               ToolTipText     =   "Quando marcado e combinado com os flags da efetivação de estoque ajustará Custos de Reposição e Vendas  "
               Top             =   3840
               Width           =   235
            End
            Begin VB.TextBox TxtEntradaCm 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8820
               MaxLength       =   1
               TabIndex        =   163
               Top             =   720
               Width           =   235
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "Desc.no Contas a Pagar :"
               Height          =   210
               Left            =   6795
               TabIndex        =   168
               Top             =   1890
               Width           =   1845
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Desc.Dedutível Contabil :"
               Height          =   210
               Left            =   6795
               TabIndex        =   205
               Top             =   1605
               Width           =   1785
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Documento Espécie :"
               Height          =   210
               Left            =   3840
               TabIndex        =   146
               Top             =   2130
               Width           =   1515
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Fidelidade :"
               Height          =   210
               Index           =   0
               Left            =   3840
               TabIndex        =   144
               Top             =   1845
               Width           =   810
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "&Devolução :"
               Height          =   210
               Left            =   3840
               TabIndex        =   142
               Top             =   1560
               Width           =   855
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&Pagar:"
               Height          =   210
               Left            =   3840
               TabIndex        =   140
               Top             =   1275
               Width           =   465
            End
            Begin VB.Label LblLivroicms 
               AutoSize        =   -1  'True
               Caption         =   "&Livros Icms :"
               Height          =   210
               Left            =   495
               TabIndex        =   100
               Top             =   135
               Width           =   915
            End
            Begin VB.Label LblLivrosipi 
               AutoSize        =   -1  'True
               Caption         =   "&Livros Ipi :"
               Height          =   210
               Left            =   495
               TabIndex        =   102
               Top             =   420
               Width           =   735
            End
            Begin VB.Label LblLivrosdip 
               AutoSize        =   -1  'True
               Caption         =   "&Livros Dip :"
               Height          =   210
               Left            =   495
               TabIndex        =   104
               Top             =   705
               Width           =   810
            End
            Begin VB.Label LblLivrosps 
               AutoSize        =   -1  'True
               Caption         =   "&Livros P.Serviço :"
               Height          =   210
               Left            =   495
               TabIndex        =   106
               Top             =   990
               Width           =   1275
            End
            Begin VB.Label LblLivrosm3 
               AutoSize        =   -1  'True
               Caption         =   "&Livros Modelo 3 :"
               Height          =   210
               Left            =   495
               TabIndex        =   108
               Top             =   1275
               Width           =   1230
            End
            Begin VB.Label LblCusto 
               AutoSize        =   -1  'True
               Caption         =   "&Custo :"
               Height          =   210
               Left            =   495
               TabIndex        =   110
               Top             =   1560
               Width           =   510
            End
            Begin VB.Label LblVista 
               AutoSize        =   -1  'True
               Caption         =   "&Vista :"
               Height          =   210
               Left            =   495
               TabIndex        =   112
               Top             =   1845
               Width           =   465
            End
            Begin VB.Label LblPrazo 
               AutoSize        =   -1  'True
               Caption         =   "&Prazo :"
               Height          =   210
               Left            =   495
               TabIndex        =   114
               Top             =   2130
               Width           =   510
            End
            Begin VB.Label LblComissao 
               AutoSize        =   -1  'True
               Caption         =   "&Comissão :"
               Height          =   210
               Left            =   495
               TabIndex        =   116
               Top             =   2415
               Width           =   795
            End
            Begin VB.Label LblReceber 
               AutoSize        =   -1  'True
               Caption         =   "&Receber :"
               Height          =   210
               Left            =   495
               TabIndex        =   120
               Top             =   2985
               Width           =   705
            End
            Begin VB.Label LblFinanceiro 
               AutoSize        =   -1  'True
               Caption         =   "&Financeiro :"
               Height          =   210
               Left            =   495
               TabIndex        =   123
               Top             =   3270
               Width           =   840
            End
            Begin VB.Label LblEstoquesaida 
               AutoSize        =   -1  'True
               Caption         =   "&Estoque Saida :"
               Height          =   210
               Left            =   3840
               TabIndex        =   148
               Top             =   2415
               Width           =   1125
            End
            Begin VB.Label LblEstoqueentrada 
               AutoSize        =   -1  'True
               Caption         =   "&Estoque Entrada :"
               Height          =   210
               Left            =   3840
               TabIndex        =   150
               Top             =   2700
               Width           =   1275
            End
            Begin VB.Label LblEstoqueoutrasaida 
               AutoSize        =   -1  'True
               Caption         =   "&Estoque Outras Saida :"
               Height          =   210
               Left            =   3840
               TabIndex        =   152
               Top             =   2985
               Width           =   1665
            End
            Begin VB.Label LblEstoqueoutraentrada 
               AutoSize        =   -1  'True
               Caption         =   "&Estoque Outras Entrada :"
               Height          =   210
               Left            =   3840
               TabIndex        =   153
               Top             =   3270
               Width           =   1815
            End
            Begin VB.Label LblOutra_1 
               AutoSize        =   -1  'True
               Caption         =   "% Sobre Pr.Venda/Custo:"
               Height          =   210
               Left            =   6795
               TabIndex        =   164
               Top             =   1035
               Width           =   1860
            End
            Begin VB.Label LblOutra_2 
               AutoSize        =   -1  'True
               Caption         =   "&Faturamento Pr. Venda :"
               Height          =   210
               Left            =   6795
               TabIndex        =   159
               Top             =   135
               Width           =   1755
            End
            Begin VB.Label LblOutra_3 
               AutoSize        =   -1  'True
               Caption         =   "Desconto Permitido :"
               Height          =   210
               Left            =   6795
               TabIndex        =   166
               Top             =   1320
               Width           =   1470
            End
            Begin VB.Label LblOutra_4 
               AutoSize        =   -1  'True
               Caption         =   "&Razao Auxiliar :"
               Height          =   210
               Left            =   6795
               TabIndex        =   171
               Top             =   2460
               Width           =   1140
            End
            Begin VB.Label LblOutra_5 
               AutoSize        =   -1  'True
               Caption         =   "&Embalagem Unitaria :"
               Height          =   210
               Left            =   6795
               TabIndex        =   173
               Top             =   2745
               Width           =   1485
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "&Comissão Remessa :"
               Height          =   210
               Left            =   495
               TabIndex        =   118
               Top             =   2700
               Width           =   1515
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               Caption         =   "&Fechamento de Caixa :"
               Height          =   210
               Left            =   3840
               TabIndex        =   129
               Top             =   135
               Width           =   1650
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Bloq.Compra Base Pedido:"
               Height          =   210
               Index           =   1
               Left            =   6795
               TabIndex        =   175
               Top             =   3030
               Width           =   1905
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "&Juros/Desc no  Pagar :"
               Height          =   210
               Left            =   6795
               TabIndex        =   189
               Top             =   2175
               Width           =   1650
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "&Faturamento a Custo Final :"
               Height          =   210
               Left            =   6795
               TabIndex        =   161
               Top             =   420
               Width           =   1965
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "&Fech.Caixa-A Receber :"
               Height          =   210
               Left            =   3840
               TabIndex        =   131
               Top             =   420
               Width           =   1740
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               Caption         =   "&Fech.Caixa-Tr.Banco :"
               Height          =   210
               Left            =   3840
               TabIndex        =   134
               Top             =   705
               Width           =   1620
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Bonificação/Ajustar CM :"
               Height          =   210
               Index           =   2
               Left            =   6795
               TabIndex        =   177
               Top             =   3315
               Width           =   1785
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "&Fech.Caixa-Estorno Vale :"
               Height          =   210
               Left            =   3840
               TabIndex        =   137
               Top             =   990
               Width           =   1890
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               Caption         =   "&Financeiro/Pagtos Futuros. :"
               Height          =   210
               Left            =   495
               TabIndex        =   125
               Top             =   3555
               Width           =   2025
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               Caption         =   "&Financeiro/Recbtos Futuros :"
               Height          =   210
               Left            =   495
               TabIndex        =   127
               Top             =   3840
               Width           =   2085
            End
            Begin VB.Label Label31 
               AutoSize        =   -1  'True
               Caption         =   "&Analisar Estoque Faturam:"
               Height          =   210
               Left            =   3840
               TabIndex        =   155
               Top             =   3570
               Width           =   1905
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "&Ajusta Preços na Gems:"
               Height          =   210
               Left            =   3840
               TabIndex        =   157
               Top             =   3840
               Width           =   1755
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               Caption         =   "&Entrada a Custo Médio :"
               Height          =   210
               Left            =   6795
               TabIndex        =   190
               Top             =   720
               Width           =   1710
            End
         End
         Begin VB.Frame FraTipos 
            Height          =   4080
            Left            =   -74950
            TabIndex        =   60
            Top             =   330
            Width           =   10035
            Begin VB.TextBox TxtFcpSt 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6420
               MaxLength       =   3
               TabIndex        =   97
               Top             =   1575
               Width           =   500
            End
            Begin VB.TextBox TxtFcp 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6420
               MaxLength       =   3
               TabIndex        =   94
               Top             =   1245
               Width           =   500
            End
            Begin VB.TextBox TxtCfopSt 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1800
               MaxLength       =   4
               TabIndex        =   67
               ToolTipText     =   "E/S  123   ou  X  000"
               Top             =   915
               Width           =   525
            End
            Begin VB.TextBox TxtCfopES 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   4
               TabIndex        =   63
               ToolTipText     =   "E/S  123   ou  X  000"
               Top             =   585
               Width           =   285
            End
            Begin VB.TextBox TxtCfop 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1800
               MaxLength       =   4
               TabIndex        =   64
               ToolTipText     =   "E/S  123   ou  X  000"
               Top             =   585
               Width           =   525
            End
            Begin VB.TextBox TxtIcms 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   70
               Top             =   1245
               Width           =   500
            End
            Begin VB.TextBox TxtPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   73
               Top             =   1575
               Width           =   500
            End
            Begin VB.TextBox TxtCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   76
               Top             =   1905
               Width           =   500
            End
            Begin VB.TextBox TxtIpi 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   79
               Top             =   2235
               Width           =   500
            End
            Begin VB.TextBox TxtIrrf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   82
               Top             =   2565
               Width           =   500
            End
            Begin VB.TextBox TxtIss 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   85
               Top             =   2895
               Width           =   500
            End
            Begin VB.TextBox TxtFiscalVista 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   88
               Top             =   3225
               Width           =   500
            End
            Begin VB.TextBox TxtTipoPagamento 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   3
               TabIndex        =   91
               Top             =   3555
               Width           =   500
            End
            Begin VB.Label LblFcpStDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   6915
               TabIndex        =   98
               Top             =   1575
               Width           =   3000
            End
            Begin VB.Label LblFcpSt 
               AutoSize        =   -1  'True
               Caption         =   "&FcpSt :"
               Height          =   210
               Left            =   5070
               TabIndex        =   96
               Top             =   1575
               Width           =   510
            End
            Begin VB.Label LblFcp 
               AutoSize        =   -1  'True
               Caption         =   "&Fcp :"
               Height          =   210
               Left            =   5070
               TabIndex        =   93
               Top             =   1245
               Width           =   360
            End
            Begin VB.Label LblFcpDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   6915
               TabIndex        =   95
               Top             =   1245
               Width           =   3000
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "&CFOP-ST :"
               Height          =   210
               Left            =   150
               TabIndex        =   66
               Top             =   915
               Width           =   750
            End
            Begin VB.Label LblCfopSTDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2320
               TabIndex        =   68
               Top             =   915
               Width           =   3570
            End
            Begin VB.Label LblCfopDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2320
               TabIndex        =   65
               Top             =   585
               Width           =   3570
            End
            Begin VB.Label LblIssDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   86
               Top             =   2895
               Width           =   3000
            End
            Begin VB.Label LblIrrfDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   83
               Top             =   2565
               Width           =   3000
            End
            Begin VB.Label LblIpiDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   80
               Top             =   2235
               Width           =   3000
            End
            Begin VB.Label LblCofinsDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   77
               Top             =   1905
               Width           =   3000
            End
            Begin VB.Label LblPisDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   74
               Top             =   1575
               Width           =   3000
            End
            Begin VB.Label LblIcmsDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   71
               Top             =   1245
               Width           =   3000
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "E/S 123   ou   X 000"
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
               Height          =   210
               Left            =   1500
               TabIndex        =   61
               Top             =   300
               Width           =   1455
            End
            Begin VB.Label LblCfop 
               AutoSize        =   -1  'True
               Caption         =   "&CFOP :"
               Height          =   210
               Left            =   150
               TabIndex        =   62
               Top             =   585
               Width           =   495
            End
            Begin VB.Label LblIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Icms :"
               Height          =   210
               Left            =   150
               TabIndex        =   69
               Top             =   1245
               Width           =   420
            End
            Begin VB.Label LblPis 
               AutoSize        =   -1  'True
               Caption         =   "&Pis :"
               Height          =   210
               Left            =   150
               TabIndex        =   72
               Top             =   1575
               Width           =   300
            End
            Begin VB.Label LblCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Cofins :"
               Height          =   210
               Left            =   150
               TabIndex        =   75
               Top             =   1905
               Width           =   555
            End
            Begin VB.Label LblIpi 
               AutoSize        =   -1  'True
               Caption         =   "&Ipi :"
               Height          =   210
               Left            =   150
               TabIndex        =   78
               Top             =   2235
               Width           =   240
            End
            Begin VB.Label LblIrrf 
               AutoSize        =   -1  'True
               Caption         =   "&Irrf :"
               Height          =   210
               Left            =   150
               TabIndex        =   81
               Top             =   2565
               Width           =   300
            End
            Begin VB.Label LblIss 
               AutoSize        =   -1  'True
               Caption         =   "&Iss :"
               Height          =   210
               Index           =   0
               Left            =   150
               TabIndex        =   84
               Top             =   2895
               Width           =   390
            End
            Begin VB.Label LblFiscalVistaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   89
               Top             =   3225
               Width           =   3000
            End
            Begin VB.Label Lblss 
               AutoSize        =   -1  'True
               Caption         =   "&Fornec.Especiais:"
               Height          =   210
               Index           =   1
               Left            =   150
               TabIndex        =   87
               Top             =   3225
               Width           =   1290
            End
            Begin VB.Label LblTipoPagamento 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Pagamento:"
               Height          =   210
               Left            =   150
               TabIndex        =   90
               Top             =   3555
               Width           =   1185
            End
            Begin VB.Label LblTipoPagamentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2000
               TabIndex        =   92
               Top             =   3555
               Width           =   3000
            End
         End
         Begin VB.Frame FraContabilidade 
            Height          =   4080
            Left            =   50
            TabIndex        =   8
            Top             =   330
            Width           =   10035
            Begin VB.TextBox TxtSituacaoFe 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   4245
               MaxLength       =   1
               TabIndex        =   14
               Top             =   360
               Width           =   285
            End
            Begin VB.TextBox TxtSituacaoFt 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   5540
               MaxLength       =   1
               TabIndex        =   16
               Top             =   360
               Width           =   285
            End
            Begin VB.TextBox TxtSituacao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   2700
               MaxLength       =   2
               TabIndex        =   12
               ToolTipText     =   "Use apenas ( TR / IS / ST / OU )"
               Top             =   360
               Width           =   500
            End
            Begin VB.TextBox TxtGrupo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1440
               MaxLength       =   3
               TabIndex        =   18
               Top             =   705
               Width           =   500
            End
            Begin VB.TextBox TxtCC 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1440
               MaxLength       =   5
               TabIndex        =   30
               Top             =   2100
               Width           =   907
            End
            Begin VB.TextBox TxtContabilidade 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   1440
               MaxLength       =   1
               TabIndex        =   10
               ToolTipText     =   "Marcar para que seja Calculado dados Contabéis"
               Top             =   360
               Width           =   235
            End
            Begin VB.TextBox TxtDebite 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1440
               MaxLength       =   13
               TabIndex        =   21
               Top             =   1050
               Width           =   1371
            End
            Begin VB.TextBox TxtCredite 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1440
               MaxLength       =   13
               TabIndex        =   24
               Top             =   1410
               Width           =   1371
            End
            Begin VB.TextBox TxtCf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1440
               MaxLength       =   7
               TabIndex        =   27
               Top             =   1755
               Width           =   907
            End
            Begin VB.Frame Frame2 
               Caption         =   "INFORMAÇÕES DE TIPOS DE MOVIMENTO SEM PRODUTOS  :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   1065
               Left            =   0
               TabIndex        =   34
               Top             =   2970
               Width           =   9975
               Begin VB.TextBox TxtCreditoCofinsPer 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   7500
                  TabIndex        =   46
                  Top             =   700
                  Width           =   1080
               End
               Begin VB.TextBox TxtCreditoPisPer 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   2400
                  TabIndex        =   40
                  Top             =   700
                  Width           =   1080
               End
               Begin VB.TextBox TxtDecreto 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1290
                  MaxLength       =   4
                  TabIndex        =   36
                  ToolTipText     =   "Informe o Decreto que assumirá no lançamento quando não informado"
                  Top             =   300
                  Width           =   820
               End
               Begin VB.TextBox TxtCreditoPis 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   2130
                  MaxLength       =   8
                  TabIndex        =   39
                  ToolTipText     =   "1-Trib. 2-Isento 3-ST 4-Outras  [Branco] Não Entra "
                  Top             =   700
                  Width           =   250
               End
               Begin VB.TextBox TxtCreditoCofins 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   7230
                  MaxLength       =   8
                  TabIndex        =   45
                  ToolTipText     =   "1-Trib. 2-Isento 3-ST 4-Outras  [Branco] Não Entra "
                  Top             =   700
                  Width           =   250
               End
               Begin VB.TextBox TxtCstPis 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   4200
                  MaxLength       =   3
                  TabIndex        =   43
                  Top             =   700
                  Width           =   500
               End
               Begin VB.TextBox TxtCstCofins 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   9240
                  MaxLength       =   3
                  TabIndex        =   49
                  Top             =   700
                  Width           =   500
               End
               Begin VB.Label Label37 
                  AutoSize        =   -1  'True
                  Caption         =   "%"
                  Height          =   210
                  Left            =   3570
                  TabIndex        =   41
                  Top             =   700
                  Width           =   150
               End
               Begin VB.Label Label22 
                  AutoSize        =   -1  'True
                  Caption         =   "%"
                  Height          =   210
                  Left            =   8610
                  TabIndex        =   47
                  ToolTipText     =   "700"
                  Top             =   700
                  Width           =   150
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Débito e Crédito de COFINS :"
                  Height          =   210
                  Index           =   4
                  Left            =   5010
                  TabIndex        =   44
                  Top             =   700
                  Width           =   2055
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Débito e Crédito de PIS :"
                  Height          =   210
                  Index           =   3
                  Left            =   255
                  TabIndex        =   38
                  Top             =   700
                  Width           =   1725
               End
               Begin VB.Label LblDecretoDescricao 
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   315
                  Left            =   2130
                  TabIndex        =   37
                  Top             =   300
                  Width           =   7575
               End
               Begin VB.Label LblIss 
                  AutoSize        =   -1  'True
                  Caption         =   "&Decreto :"
                  Height          =   210
                  Index           =   3
                  Left            =   255
                  TabIndex        =   35
                  Top             =   300
                  Width           =   660
               End
               Begin VB.Label Label24 
                  AutoSize        =   -1  'True
                  Caption         =   "&Cst :"
                  Height          =   210
                  Left            =   3840
                  TabIndex        =   42
                  Top             =   700
                  Width           =   330
               End
               Begin VB.Label Label36 
                  AutoSize        =   -1  'True
                  Caption         =   "&Cst :"
                  Height          =   210
                  Left            =   8880
                  TabIndex        =   48
                  Top             =   700
                  Width           =   330
               End
            End
            Begin VB.TextBox TxtHistorico 
               Height          =   510
               Left            =   1440
               MaxLength       =   512
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   33
               ToolTipText     =   "A Descrição efetuada aqui será o início do histórico dos lançamentos automaticos da contabilidade"
               Top             =   2430
               Width           =   8370
            End
            Begin Threed.SSFrame SSFrame3 
               Height          =   615
               Left            =   6345
               TabIndex        =   57
               Top             =   1650
               Width           =   3465
               _Version        =   65536
               _ExtentX        =   6112
               _ExtentY        =   1085
               _StockProps     =   14
               Caption         =   "PIS / COFINS"
               ForeColor       =   192
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Alignment       =   2
               Font3D          =   1
               Begin VB.TextBox TxtIncidentePisCofins 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   315
                  Left            =   3030
                  MaxLength       =   1
                  TabIndex        =   59
                  ToolTipText     =   "Quando marcado o sistema assume a Incidência de  Débito e Crédito de Pis e Cofins para Faturamento"
                  Top             =   180
                  Width           =   285
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Débito e Crédito de PIS e COFINS :"
                  Height          =   210
                  Index           =   5
                  Left            =   105
                  TabIndex        =   58
                  Top             =   255
                  Width           =   2460
               End
            End
            Begin Threed.SSFrame SSFrame2 
               Height          =   1275
               Left            =   6345
               TabIndex        =   50
               Top             =   255
               Width           =   3465
               _Version        =   65536
               _ExtentX        =   6112
               _ExtentY        =   2249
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
               Begin VB.TextBox TxtDCDefault 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   315
                  Left            =   3060
                  MaxLength       =   1
                  TabIndex        =   52
                  ToolTipText     =   "Quando marcado o sistema assume o Débito e Crédito e não o Banco de Origem"
                  Top             =   210
                  Width           =   285
               End
               Begin VB.TextBox TxtConcatenaCre 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   315
                  Left            =   3060
                  MaxLength       =   1
                  TabIndex        =   56
                  Top             =   915
                  Width           =   285
               End
               Begin VB.TextBox TxtConcatenaDeb 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   315
                  Left            =   3060
                  MaxLength       =   1
                  TabIndex        =   54
                  Top             =   570
                  Width           =   285
               End
               Begin VB.Label Label28 
                  AutoSize        =   -1  'True
                  Caption         =   "&Ignorar Vínculo Cta.Bco (D/C- Financ) :"
                  Height          =   210
                  Left            =   100
                  TabIndex        =   51
                  Top             =   210
                  Width           =   2805
               End
               Begin VB.Label Label18 
                  AutoSize        =   -1  'True
                  Caption         =   "&Concatenar Créditos no Diário e Razão :"
                  Height          =   210
                  Left            =   100
                  TabIndex        =   55
                  Top             =   915
                  Width           =   2895
               End
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  Caption         =   "&Concatena Débitos  no Diário e Razão :"
                  Height          =   210
                  Left            =   100
                  TabIndex        =   53
                  Top             =   570
                  Width           =   2820
               End
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "&Sit.Frete:"
               Height          =   210
               Left            =   4800
               TabIndex        =   15
               Top             =   360
               Width           =   645
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "&Sit.Fora Est:"
               Height          =   210
               Left            =   3345
               TabIndex        =   13
               Top             =   360
               Width           =   870
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&Situação :"
               Height          =   210
               Left            =   1950
               TabIndex        =   11
               Top             =   360
               Width           =   720
            End
            Begin VB.Label LblCCDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2340
               TabIndex        =   31
               Top             =   2100
               Width           =   3480
            End
            Begin VB.Label LblCFDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2340
               TabIndex        =   28
               Top             =   1755
               Width           =   3480
            End
            Begin VB.Label LblCrediteDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2820
               TabIndex        =   25
               Top             =   1410
               Width           =   3000
            End
            Begin VB.Label LblDebiteDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2820
               TabIndex        =   22
               Top             =   1050
               Width           =   3000
            End
            Begin VB.Label LblGrupoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1935
               TabIndex        =   19
               Top             =   705
               Width           =   3885
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&Grupo :"
               Height          =   210
               Left            =   135
               TabIndex        =   17
               Top             =   705
               Width           =   540
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&C.Custo:"
               Height          =   210
               Left            =   135
               TabIndex        =   29
               Top             =   2100
               Width           =   615
            End
            Begin VB.Label LblContabilidade 
               AutoSize        =   -1  'True
               Caption         =   "&Contabilidade :"
               Height          =   210
               Left            =   135
               TabIndex        =   9
               Top             =   360
               Width           =   1050
            End
            Begin VB.Label LblDebite 
               AutoSize        =   -1  'True
               Caption         =   "&Debite :"
               Height          =   210
               Left            =   135
               TabIndex        =   20
               Top             =   1050
               Width           =   540
            End
            Begin VB.Label LblCredite 
               AutoSize        =   -1  'True
               Caption         =   "&Credite :"
               Height          =   210
               Left            =   135
               TabIndex        =   23
               Top             =   1410
               Width           =   600
            End
            Begin VB.Label LblCf 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Financeira :"
               Height          =   210
               Left            =   135
               TabIndex        =   26
               Top             =   1755
               Width           =   1125
            End
            Begin VB.Label LblHistorico 
               Caption         =   "&Histórico Contábilidade :"
               Height          =   480
               Left            =   135
               TabIndex        =   32
               Top             =   2430
               Width           =   1185
            End
         End
      End
      Begin VB.TextBox TxtVinculo 
         Alignment       =   2  'Center
         Height          =   380
         Left            =   8070
         MaxLength       =   3
         TabIndex        =   5
         Top             =   190
         Width           =   585
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   1000
         MaxLength       =   3
         TabIndex        =   2
         Top             =   200
         Width           =   500
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1490
         MaxLength       =   60
         TabIndex        =   3
         Top             =   200
         Width           =   5730
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   180
         TabIndex        =   192
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   193
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadTipoMovimento.frx":037A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   194
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadTipoMovimento.frx":0ACC
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   195
         Top             =   5160
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   196
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadTipoMovimento.frx":121E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   197
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadTipoMovimento.frx":1970
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   198
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadTipoMovimento.frx":20C2
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   199
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   200
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10230
         Top             =   5490
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10680
         Top             =   5430
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":265C
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":2978
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":2C94
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":2FB0
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":388C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":3BA8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":3FFC
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":4450
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":476C
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadTipoMovimento.frx":4A86
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10740
         TabIndex        =   188
         ToolTipText     =   "EFETIVAR"
         Top             =   4530
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadTipoMovimento.frx":4DA0
      End
      Begin VB.Label LblVinculoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   380
         Left            =   8685
         TabIndex        =   6
         Top             =   190
         Width           =   2280
      End
      Begin VB.Label LblVinculo 
         AutoSize        =   -1  'True
         Caption         =   "&Vínculo :"
         Height          =   210
         Left            =   7320
         TabIndex        =   4
         Top             =   240
         Width           =   630
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   315
         Left            =   300
         TabIndex        =   1
         Top             =   200
         Width           =   585
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   201
      Top             =   0
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExcluir"
            Object.ToolTipText     =   "Excluir"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrupo"
            Object.ToolTipText     =   "Cadastro de Grupos"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label LblIss 
      AutoSize        =   -1  'True
      Caption         =   "&Iss :"
      Height          =   195
      Index           =   2
      Left            =   6090
      TabIndex        =   202
      Top             =   960
      Width           =   375
   End
End
Attribute VB_Name = "FrmCadTipoMovimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadTipoMovimento As Recordset
Dim TblCadTipoMovimentoAux As Recordset
Dim Codigo As String
Dim TipoVinculado As Integer
Dim PerHeight As Double
Dim PerWidth As Double
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    CarregaReinf4020NatRend
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadTipoMovimentos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
'    Exportar
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadTipoMovimentos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
    If Not (ArquivExiste(Arq)) Then
        TlbOpcoes.Buttons(12).Visible = False
        TlbOpcoes.Buttons(13).Visible = False
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    QtdBotao = "08"
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CadTipoMovimento"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr(QtdBotao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + MSqlStr(UCase("CadTipoMovimento"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CadTipoMovimento ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CadTipoMovimento"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Inclusão"
        Botao(2) = "Exclusão"
        Botao(3) = "Alteração"
        Botao(4) = "Verificar"
        Botao(5) = "Consultar"
        Botao(6) = "Grid de Consulta"
        Botao(7) = "Listagens"
        Botao(8) = "Grupos"
        For A = 1 To QtdBotao
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("CadTipoMovimento")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(QtdBotao, "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CadTipoMovimento"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Botaoacesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " ProGrAma = " + MSqlStr(UCase("CadTipoMovimento")) + Chr(13)
    SQL = SQL + " AND   Usuario = " + MSqlStr(UsuarioOracle)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    If Not (TblCons.EOF) Then
        If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False Else TlbOpcoes.Buttons(1).Visible = True
        If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False Else TlbOpcoes.Buttons(2).Visible = True
        If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False Else TlbOpcoes.Buttons(3).Visible = True
        If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(4).Visible = False Else TlbOpcoes.Buttons(4).Visible = True
        If Mid(TblCons("BotaoAcesso"), 5, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False Else TlbOpcoes.Buttons(5).Visible = True
        If Mid(TblCons("BotaoAcesso"), 6, 1) <> "X" Then TlbOpcoes.Buttons(6).Visible = False Else TlbOpcoes.Buttons(6).Visible = True
        If Mid(TblCons("BotaoAcesso"), 7, 1) <> "X" Then TlbOpcoes.Buttons(7).Visible = False Else TlbOpcoes.Buttons(7).Visible = True
        If Mid(TblCons("BotaoAcesso"), 8, 1) <> "X" Then TlbOpcoes.Buttons(9).Visible = False Else TlbOpcoes.Buttons(9).Visible = True
    End If
    Set TblCons = Nothing
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptCodigo.Visible = False
    OptNome.Visible = False
    Limpa_Campos
    Desativa_Campos
    CmdOkEfetivar.Visible = False
    Set TblCons = Nothing
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtVinculo.Enabled = True
    TxtGrupo.Enabled = True
    TxtSituacao.Enabled = True
    TxtSituacaoFe.Enabled = True
    TxtSituacaoFt.Enabled = True
    TxtContabilidade.Enabled = True
    TxtDebite.Enabled = True
    TxtCredite.Enabled = True
    TxtDCDefault.Enabled = True
    TxtIncidentePisCofins.Enabled = True
    TxtConcatenaDeb.Enabled = True
    TxtConcatenaCre.Enabled = True
    TxtCf.Enabled = True
    TxtCC.Enabled = True
    TxtCfop.Enabled = True
    TxtCfopSt.Enabled = True
    TxtCfopES.Enabled = True
    TxtIcms.Enabled = True
    TxtPis.Enabled = True
    TxtCofins.Enabled = True
    TxtIpi.Enabled = True
    TxtIrrf.Enabled = True
    TxtIss.Enabled = True
    TxtFiscalVista.Enabled = True
    TxtTipoPagamento.Enabled = True
    TxtFcp.Enabled = True
    TxtFcpSt.Enabled = True
    TxtDecreto.Enabled = True
    TxtCreditoPis.Enabled = True
    TxtCreditoPisPer.Enabled = True
    TxtCstPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtCreditoCofins.Enabled = True
    TxtCreditoCofinsPer.Enabled = True
    TxtLivrosipi.Enabled = True
    TxtLivrosdip.Enabled = True
    TxtLivrosps.Enabled = True
    TxtLivrosm3.Enabled = True
    TxtCusto.Enabled = True
    TxtVista.Enabled = True
    TxtPrazo.Enabled = True
    TxtComissao.Enabled = True
    TxtComissaoRemessa.Enabled = True
    TxtReceber.Enabled = True
    TxtFinanceiro.Enabled = True
    TxtCxPgto.Enabled = True
    TxtCxRecbto.Enabled = True
    TxtCaixa.Enabled = True
    TxtCaixaPosNeg.Enabled = True
    TxtCaixaReceber.Enabled = True
    TxtCaixaTransfBco.Enabled = True
    TxtCaixaTransfBcoDef.Enabled = True
    TxtCaixaTransfDif.Enabled = True
    TxtCaixaEstorno.Enabled = True
    TxtEstoquesaida.Enabled = True
    TxtEstoqueentrada.Enabled = True
    TxtEstoqueSaidaDv.Enabled = True
    TxtEstoqueEntradaDv.Enabled = True
    TxtEstoqueFat.Enabled = True
    TxtAjustaPrecoGems.Enabled = True
    TxtFaturaCusto.Enabled = True
    TxtEntradaCm.Enabled = True
    TxtOutra_1.Enabled = True
    TxtOutra_2.Enabled = True
    TxtOutra_3.Enabled = True
    TxtDescDedut.Enabled = True
    TxtDescDedutDupl.Enabled = True
    TxtJurDesc.Enabled = True
    TxtOutra_4.Enabled = True
    TxtEmbalagemUnitaria.Enabled = True
    TxtLivrosIcms.Enabled = True
    TxtPagar.Enabled = True
    TxtDevolucao.Enabled = True
    TxtFidelidade.Enabled = True
    TxtBonificacao.Enabled = True
    TxtBloqCompra.Enabled = True
    TxtDocumentoEspecie.Enabled = True
    TxtDocumentoEspecieRec.Enabled = True
    TxtEnergiaEletrica.Enabled = True
    TxtTransporte.Enabled = True
    TxtTelecomunicacao.Enabled = True
    TxtReinf4020NatRend.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtVinculo.Enabled = False
    TxtGrupo.Enabled = False
    TxtSituacao.Enabled = False
    TxtSituacaoFe.Enabled = False
    TxtSituacaoFt.Enabled = False
    TxtContabilidade.Enabled = False
    TxtDebite.Enabled = False
    TxtCredite.Enabled = False
    TxtDCDefault.Enabled = False
    TxtIncidentePisCofins.Enabled = False
    TxtConcatenaDeb.Enabled = False
    TxtConcatenaCre.Enabled = False
    TxtCf.Enabled = False
    TxtCC.Enabled = False
    TxtCfop.Enabled = False
    TxtCfopSt.Enabled = False
    TxtCfopES.Enabled = False
    TxtIcms.Enabled = False
    TxtPis.Enabled = False
    TxtCofins.Enabled = False
    TxtIpi.Enabled = False
    TxtIrrf.Enabled = False
    TxtIss.Enabled = False
    TxtFiscalVista.Enabled = False
    TxtTipoPagamento.Enabled = False
    TxtFcp.Enabled = False
    TxtFcpSt.Enabled = False
    TxtDecreto.Enabled = False
    TxtCreditoPis.Enabled = False
    TxtCreditoPisPer.Enabled = False
    TxtCstPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtCreditoCofins.Enabled = False
    TxtCreditoCofinsPer.Enabled = False
    TxtLivrosipi.Enabled = False
    TxtLivrosdip.Enabled = False
    TxtLivrosps.Enabled = False
    TxtLivrosm3.Enabled = False
    TxtCusto.Enabled = False
    TxtVista.Enabled = False
    TxtPrazo.Enabled = False
    TxtComissao.Enabled = False
    TxtComissaoRemessa.Enabled = False
    TxtReceber.Enabled = False
    TxtFinanceiro.Enabled = False
    TxtCxPgto.Enabled = False
    TxtCxRecbto.Enabled = False
    TxtCaixa.Enabled = False
    TxtCaixaPosNeg.Enabled = False
    TxtCaixaReceber.Enabled = False
    TxtCaixaTransfBco.Enabled = False
    TxtCaixaTransfBcoDef.Enabled = False
    TxtCaixaTransfDif.Enabled = False
    TxtCaixaEstorno.Enabled = False
    TxtEstoquesaida.Enabled = False
    TxtEstoqueentrada.Enabled = False
    TxtEstoqueSaidaDv.Enabled = False
    TxtEstoqueEntradaDv.Enabled = False
    TxtEstoqueFat.Enabled = False
    TxtAjustaPrecoGems.Enabled = False
    TxtFaturaCusto.Enabled = False
    TxtEntradaCm.Enabled = False
    TxtOutra_1.Enabled = False
    TxtOutra_2.Enabled = False
    TxtOutra_3.Enabled = False
    TxtDescDedut.Enabled = False
    TxtDescDedutDupl.Enabled = False
    TxtJurDesc.Enabled = False
    TxtOutra_4.Enabled = False
    TxtEmbalagemUnitaria.Enabled = False
    TxtLivrosIcms.Enabled = False
    TxtPagar.Enabled = False
    TxtDevolucao.Enabled = False
    TxtFidelidade.Enabled = False
    TxtBonificacao.Enabled = False
    TxtBloqCompra.Enabled = False
    TxtDocumentoEspecie.Enabled = False
    TxtDocumentoEspecieRec.Enabled = False
    TxtEnergiaEletrica.Enabled = False
    TxtTransporte.Enabled = False
    TxtTelecomunicacao.Enabled = False
    TxtReinf4020NatRend.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblCadTipoMovimento("Codigo"))
    Set TblCadTipoMovimentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadTipoMovimentoAux("Codigo"))) Then TxtCodigo = TblCadTipoMovimentoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Nome"))) Then TxtNome = TblCadTipoMovimentoAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Vinculo"))) Then TxtVinculo = TblCadTipoMovimentoAux("Vinculo") Else TxtVinculo = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Grupo"))) Then TxtGrupo = TblCadTipoMovimentoAux("Grupo") Else TxtGrupo = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Situacao"))) Then TxtSituacao = TblCadTipoMovimentoAux("Situacao") Else TxtSituacao = ""
    If Not (IsNull(TblCadTipoMovimentoAux("SituacaoFe"))) Then TxtSituacaoFe = TblCadTipoMovimentoAux("SituacaoFe") Else TxtSituacaoFe = ""
    If Not (IsNull(TblCadTipoMovimentoAux("SituacaoFt"))) Then TxtSituacaoFt = TblCadTipoMovimentoAux("SituacaoFt") Else TxtSituacaoFt = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Contabilidade"))) Then TxtContabilidade = TblCadTipoMovimentoAux("Contabilidade") Else TxtContabilidade = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Debite"))) Then TxtDebite = TblCadTipoMovimentoAux("Debite") Else TxtDebite = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DCDefault"))) Then TxtDCDefault = TblCadTipoMovimentoAux("DCDefault") Else TxtDCDefault = ""
    If Not (IsNull(TblCadTipoMovimentoAux("IncidentePisCofins"))) Then TxtIncidentePisCofins = TblCadTipoMovimentoAux("IncidentePisCofins") Else TxtIncidentePisCofins = ""
    If Not (IsNull(TblCadTipoMovimentoAux("ConcatenaDeb"))) Then TxtConcatenaDeb = TblCadTipoMovimentoAux("ConcatenaDeb") Else TxtConcatenaDeb = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Credite"))) Then TxtCredite = TblCadTipoMovimentoAux("Credite") Else TxtCredite = ""
    If Not (IsNull(TblCadTipoMovimentoAux("ConcatenaCre"))) Then TxtConcatenaCre = TblCadTipoMovimentoAux("ConcatenaCre") Else TxtConcatenaCre = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Cf"))) Then TxtCf = TblCadTipoMovimentoAux("Cf") Else TxtCf = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CC"))) Then TxtCC = TblCadTipoMovimentoAux("CC") Else TxtCC = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Cfop"))) Then
        TxtCfopES = Left(TblCadTipoMovimentoAux("Cfop"), 1)
        TxtCfop = Right(TblCadTipoMovimentoAux("Cfop"), 3)
        TxtCfopSt = TblCadTipoMovimentoAux("CfopSt")
    Else
        TxtCfopES = ""
        TxtCfop = ""
        TxtCfopSt = ""
    End If
    If Not (IsNull(TblCadTipoMovimentoAux("Icms"))) Then TxtIcms = TblCadTipoMovimentoAux("Icms") Else TxtIcms = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Pis"))) Then TxtPis = TblCadTipoMovimentoAux("Pis") Else TxtPis = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Cofins"))) Then TxtCofins = TblCadTipoMovimentoAux("Cofins") Else TxtCofins = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Ipi"))) Then TxtIpi = TblCadTipoMovimentoAux("Ipi") Else TxtIpi = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Irrf"))) Then TxtIrrf = TblCadTipoMovimentoAux("Irrf") Else TxtIrrf = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Iss"))) Then TxtIss = TblCadTipoMovimentoAux("Iss") Else TxtIss = ""
    If Not (IsNull(TblCadTipoMovimentoAux("FiscalVista"))) Then TxtFiscalVista = TblCadTipoMovimentoAux("FiscalVista") Else TxtFiscalVista = ""
    If Not (IsNull(TblCadTipoMovimentoAux("TipoPagamento"))) Then TxtTipoPagamento = TblCadTipoMovimentoAux("TipoPagamento") Else TxtTipoPagamento = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Fcp"))) Then TxtFcp = TblCadTipoMovimentoAux("Fcp") Else TxtFcp = ""
    If Not (IsNull(TblCadTipoMovimentoAux("FcpSt"))) Then TxtFcpSt = TblCadTipoMovimentoAux("FcpSt") Else TxtFcpSt = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Decreto"))) Then TxtDecreto = TblCadTipoMovimentoAux("Decreto") Else TxtDecreto = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CreditoPis"))) Then TxtCreditoPis = TblCadTipoMovimentoAux("CreditoPis") Else TxtCreditoPis = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CreditoPisPer"))) Then TxtCreditoPisPer = TblCadTipoMovimentoAux("CreditoPisPer") Else TxtCreditoPisPer = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CreditoCofins"))) Then TxtCreditoCofins = TblCadTipoMovimentoAux("CreditoCofins") Else TxtCreditoCofins = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CreditoCofinsPer"))) Then TxtCreditoCofinsPer = TblCadTipoMovimentoAux("CreditoCofinsPer") Else TxtCreditoCofinsPer = ""
    
    If Not (IsNull(TblCadTipoMovimentoAux("CstPis"))) Then TxtCstPis = TblCadTipoMovimentoAux("CstPis") Else TxtCstPis = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CstCofins"))) Then TxtCstCofins = TblCadTipoMovimentoAux("CstCofins") Else TxtCstCofins = ""
    
    If Not (IsNull(TblCadTipoMovimentoAux("Livrosipi"))) Then TxtLivrosipi = TblCadTipoMovimentoAux("Livrosipi") Else TxtLivrosipi = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Livrosdip"))) Then TxtLivrosdip = TblCadTipoMovimentoAux("Livrosdip") Else TxtLivrosdip = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Livrosps"))) Then TxtLivrosps = TblCadTipoMovimentoAux("Livrosps") Else TxtLivrosps = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Livrosm3"))) Then TxtLivrosm3 = TblCadTipoMovimentoAux("Livrosm3") Else TxtLivrosm3 = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Custo"))) Then TxtCusto = TblCadTipoMovimentoAux("Custo") Else TxtCusto = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Vista"))) Then TxtVista = TblCadTipoMovimentoAux("Vista") Else TxtVista = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Prazo"))) Then TxtPrazo = TblCadTipoMovimentoAux("Prazo") Else TxtPrazo = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Comissao"))) Then TxtComissao = TblCadTipoMovimentoAux("Comissao") Else TxtComissao = ""
    If Not (IsNull(TblCadTipoMovimentoAux("ComissaoRemessa"))) Then TxtComissaoRemessa = TblCadTipoMovimentoAux("ComissaoRemessa") Else TxtComissaoRemessa = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Receber"))) Then TxtReceber = TblCadTipoMovimentoAux("Receber") Else TxtReceber = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Financeiro"))) Then TxtFinanceiro = TblCadTipoMovimentoAux("Financeiro") Else TxtFinanceiro = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CxPgto"))) Then TxtCxPgto = TblCadTipoMovimentoAux("CxPgto") Else TxtCxPgto = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CxRecbto"))) Then TxtCxRecbto = TblCadTipoMovimentoAux("CxRecbto") Else TxtCxRecbto = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Caixa"))) Then TxtCaixa = TblCadTipoMovimentoAux("Caixa") Else TxtCaixa = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaPosNeg"))) Then TxtCaixaPosNeg = TblCadTipoMovimentoAux("CaixaPosNeg") Else TxtCaixaPosNeg = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaReceber"))) Then TxtCaixaReceber = TblCadTipoMovimentoAux("CaixaReceber") Else TxtCaixaReceber = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaTransfBco"))) Then TxtCaixaTransfBco = TblCadTipoMovimentoAux("CaixaTransfBco") Else TxtCaixaTransfBco = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaTransfBcoDef"))) Then TxtCaixaTransfBcoDef = TblCadTipoMovimentoAux("CaixaTransfBcoDef") Else TxtCaixaTransfBcoDef = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaTransfDif"))) Then TxtCaixaTransfDif = TblCadTipoMovimentoAux("CaixaTransfDif") Else TxtCaixaTransfDif = ""
    If Not (IsNull(TblCadTipoMovimentoAux("CaixaEstorno"))) Then TxtCaixaEstorno = TblCadTipoMovimentoAux("CaixaEstorno") Else TxtCaixaEstorno = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Estoquesaida"))) Then TxtEstoquesaida = TblCadTipoMovimentoAux("Estoquesaida") Else TxtEstoquesaida = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Estoqueentrada"))) Then TxtEstoqueentrada = TblCadTipoMovimentoAux("Estoqueentrada") Else TxtEstoqueentrada = ""
    If Not (IsNull(TblCadTipoMovimentoAux("EstoqueSaidaDv"))) Then TxtEstoqueSaidaDv = TblCadTipoMovimentoAux("EstoqueSaidaDv") Else TxtEstoqueSaidaDv = ""
    If Not (IsNull(TblCadTipoMovimentoAux("EstoqueEntradaDv"))) Then TxtEstoqueEntradaDv = TblCadTipoMovimentoAux("EstoqueEntradaDv") Else TxtEstoqueEntradaDv = ""
    If Not (IsNull(TblCadTipoMovimentoAux("EstoqueFat"))) Then TxtEstoqueFat = TblCadTipoMovimentoAux("EstoqueFat") Else TxtEstoqueFat = ""
    If Not (IsNull(TblCadTipoMovimentoAux("AjustaPrecoGems"))) Then TxtAjustaPrecoGems = TblCadTipoMovimentoAux("AjustaPrecoGems") Else TxtAjustaPrecoGems = ""
    If Not (IsNull(TblCadTipoMovimentoAux("FaturaCusto"))) Then TxtFaturaCusto = TblCadTipoMovimentoAux("FaturaCusto") Else TxtFaturaCusto = ""
    If Not (IsNull(TblCadTipoMovimentoAux("EntradaCm"))) Then TxtEntradaCm = TblCadTipoMovimentoAux("EntradaCm") Else TxtEntradaCm = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Outra_1"))) Then TxtOutra_1 = TblCadTipoMovimentoAux("Outra_1") Else TxtOutra_1 = ""
    MascTip = "99#,###": MascCpo = TxtOutra_1: Mascara: TxtOutra_1 = MascRet
    If Not (IsNull(TblCadTipoMovimentoAux("Outra_2"))) Then TxtOutra_2 = TblCadTipoMovimentoAux("Outra_2") Else TxtOutra_2 = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Outra_3"))) Then TxtOutra_3 = TblCadTipoMovimentoAux("Outra_3") Else TxtOutra_3 = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DescDedut"))) Then TxtDescDedut = TblCadTipoMovimentoAux("DescDedut") Else TxtDescDedut = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DescDedutDupl"))) Then TxtDescDedutDupl = TblCadTipoMovimentoAux("DescDedutDupl") Else TxtDescDedutDupl = ""
    If Not (IsNull(TblCadTipoMovimentoAux("JurDesc"))) Then TxtJurDesc = TblCadTipoMovimentoAux("JurDesc") Else TxtJurDesc = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Outra_4"))) Then TxtOutra_4 = TblCadTipoMovimentoAux("Outra_4") Else TxtOutra_4 = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Outra_5"))) Then TxtEmbalagemUnitaria = TblCadTipoMovimentoAux("Outra_5") Else TxtEmbalagemUnitaria = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Livrosicms"))) Then TxtLivrosIcms = TblCadTipoMovimentoAux("Livrosicms") Else TxtLivrosIcms = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Pagar"))) Then TxtPagar = TblCadTipoMovimentoAux("Pagar") Else TxtPagar = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Devolucao"))) Then TxtDevolucao = TblCadTipoMovimentoAux("Devolucao") Else TxtDevolucao = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Fidelidade"))) Then TxtFidelidade = TblCadTipoMovimentoAux("Fidelidade") Else TxtFidelidade = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Bonificacao"))) Then TxtBonificacao = TblCadTipoMovimentoAux("Bonificacao") Else TxtBonificacao = ""
    If Not (IsNull(TblCadTipoMovimentoAux("BloqCompra"))) Then TxtBloqCompra = TblCadTipoMovimentoAux("BloqCompra") Else TxtBloqCompra = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DocumentoEspecie"))) Then TxtDocumentoEspecie = TblCadTipoMovimentoAux("DocumentoEspecie") Else TxtDocumentoEspecie = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DocumentoEspecieRec"))) Then TxtDocumentoEspecieRec = TblCadTipoMovimentoAux("DocumentoEspecieRec") Else TxtDocumentoEspecieRec = ""
    If Not (IsNull(TblCadTipoMovimentoAux("EnergiaEletrica"))) Then TxtEnergiaEletrica = TblCadTipoMovimentoAux("EnergiaEletrica") Else TxtEnergiaEletrica = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Transporte"))) Then TxtTransporte = TblCadTipoMovimentoAux("Transporte") Else TxtTransporte = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Telecomunicacao"))) Then TxtTelecomunicacao = TblCadTipoMovimentoAux("Telecomunicacao") Else TxtTelecomunicacao = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Reinf4020NatRend"))) Then TxtReinf4020NatRend = TblCadTipoMovimentoAux("Reinf4020NatRend") Else TxtReinf4020NatRend = ""
    If TxtCreditoPis = "" Then TxtCreditoCofins = "": TxtCreditoCofinsPer = "0,00": TxtCstPis = ""
    If TxtCreditoCofins = "" Then TxtCreditoPis = "": TxtCreditoPisPer = "0,00": TxtCstCofins = ""
    
    MascTip = "9#,##": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
    MascTip = "9#,##": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
    Codigo = TxtCodigo
    DescricaoVinculo
    DescricaoGrupo
    DescricaoIcms
    DescricaoDebite
    DescricaoCredite
    DescricaoCF
    DescricaoCC
    DescricaoLivCfop
    DescricaoLivCfopSt
    DescricaoPis
    DescricaoCofins
    DescricaoIpi
    DescricaoIrrf
    DescricaoIss
    DescricaoFiscalVista
    DescricaoTipopagamento
    DescricaoFcp
    DescricaoFcpSt
    DescricaoDecreto
    DescricaoReinf4020NatRend
    AnalisaGrupo
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '----------------------------------------------------------------------------------------------------------------
    If TxtContabilidade = "X" Then
        SQL = " SELECT Descricao FROM ContHistorico WHERE Codigo = " + MSqlStr("0" + TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            SQL = " INSERT INTO ContHistorico (Codigo,Descricao) VALUES (" + MSqlStr("0" + TxtCodigo) + "," + MSqlStr(TxtHistorico) + ")"
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " UPDATE ContHistorico SET Descricao = " + MSqlStr(TxtHistorico) + "  WHERE Codigo = " + MSqlStr("0" + TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
        End If
       Set TblCons = Nothing
    
    End If
    '----------------------------------------------------------------------------------------------------------------
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A60"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Vinculo": CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Situacao": CpoTxt(NCpo) = TxtSituacao: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "SituacaoFe": CpoTxt(NCpo) = TxtSituacaoFe: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "SituacaoFt": CpoTxt(NCpo) = TxtSituacaoFt: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Contabilidade": CpoTxt(NCpo) = TxtContabilidade: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Debite": CpoTxt(NCpo) = TxtDebite: CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "DCDefault": CpoTxt(NCpo) = TxtDCDefault: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IncidentePisCofins": CpoTxt(NCpo) = TxtIncidentePisCofins: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ConcatenaDeb": CpoTxt(NCpo) = TxtConcatenaDeb: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Credite": CpoTxt(NCpo) = TxtCredite: CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ConcatenaCre": CpoTxt(NCpo) = TxtConcatenaCre: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cf": CpoTxt(NCpo) = TxtCf: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CC": CpoTxt(NCpo) = TxtCC: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfopES + TxtCfop: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CfopSt": CpoTxt(NCpo) = TxtCfopSt: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Pis": CpoTxt(NCpo) = TxtPis: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cofins": CpoTxt(NCpo) = TxtCofins: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ipi": CpoTxt(NCpo) = TxtIpi: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Irrf": CpoTxt(NCpo) = TxtIrrf: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Iss": CpoTxt(NCpo) = TxtIss: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FiscalVista": CpoTxt(NCpo) = TxtFiscalVista: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoPagamento": CpoTxt(NCpo) = TxtTipoPagamento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fcp": CpoTxt(NCpo) = TxtFcp: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FcpSt": CpoTxt(NCpo) = TxtFcpSt: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Decreto": CpoTxt(NCpo) = TxtDecreto: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoPis": CpoTxt(NCpo) = TxtCreditoPis: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoPisPer": CpoTxt(NCpo) = TxtCreditoPisPer: CpoMas(NCpo) = "9#.######"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoCofins": CpoTxt(NCpo) = TxtCreditoCofins: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoCofinsPer": CpoTxt(NCpo) = TxtCreditoCofinsPer: CpoMas(NCpo) = "9#.######"
    
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "A2"
    
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Vista": CpoTxt(NCpo) = TxtVista: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Prazo": CpoTxt(NCpo) = TxtPrazo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Comissao": CpoTxt(NCpo) = TxtComissao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ComissaoRemessa": CpoTxt(NCpo) = TxtComissaoRemessa: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Estoquesaida": CpoTxt(NCpo) = TxtEstoquesaida: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Estoqueentrada": CpoTxt(NCpo) = TxtEstoqueentrada: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EstoqueSaidaDv": CpoTxt(NCpo) = TxtEstoqueSaidaDv: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EstoqueEntradaDv": CpoTxt(NCpo) = TxtEstoqueEntradaDv: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EstoqueFat": CpoTxt(NCpo) = TxtEstoqueFat: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "AjustaPrecoGems": CpoTxt(NCpo) = TxtAjustaPrecoGems: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FaturaCusto": CpoTxt(NCpo) = TxtFaturaCusto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EntradaCm": CpoTxt(NCpo) = TxtEntradaCm: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Livrosicms": CpoTxt(NCpo) = TxtLivrosIcms: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Livrosipi": CpoTxt(NCpo) = TxtLivrosipi: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Livrosdip": CpoTxt(NCpo) = TxtLivrosdip: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Livrosps": CpoTxt(NCpo) = TxtLivrosps: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Livrosm3": CpoTxt(NCpo) = TxtLivrosm3: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Receber": CpoTxt(NCpo) = TxtReceber: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Pagar": CpoTxt(NCpo) = TxtPagar: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Devolucao": CpoTxt(NCpo) = TxtDevolucao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fidelidade": CpoTxt(NCpo) = TxtFidelidade: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bonificacao": CpoTxt(NCpo) = TxtBonificacao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "BloqCompra": CpoTxt(NCpo) = TxtBloqCompra: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = TxtDocumentoEspecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "DocumentoEspecieRec": CpoTxt(NCpo) = TxtDocumentoEspecieRec: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Financeiro": CpoTxt(NCpo) = TxtFinanceiro: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CxPgto": CpoTxt(NCpo) = TxtCxPgto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CxRecbto": CpoTxt(NCpo) = TxtCxRecbto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Caixa": CpoTxt(NCpo) = TxtCaixa: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaPosNeg": CpoTxt(NCpo) = TxtCaixaPosNeg: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaReceber": CpoTxt(NCpo) = TxtCaixaReceber: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaTransfBco": CpoTxt(NCpo) = TxtCaixaTransfBco: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaTransfBcoDef": CpoTxt(NCpo) = TxtCaixaTransfBcoDef: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaTransfDif": CpoTxt(NCpo) = TxtCaixaTransfDif: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CaixaEstorno": CpoTxt(NCpo) = TxtCaixaEstorno: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Custo": CpoTxt(NCpo) = TxtCusto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Outra_1": CpoTxt(NCpo) = TxtOutra_1: CpoMas(NCpo) = "99#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Outra_2": CpoTxt(NCpo) = TxtOutra_2: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Outra_3": CpoTxt(NCpo) = TxtOutra_3: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "DescDedut": CpoTxt(NCpo) = TxtDescDedut: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "DescDedutDupl": CpoTxt(NCpo) = TxtDescDedutDupl: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "JurDesc": CpoTxt(NCpo) = TxtJurDesc: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Outra_4": CpoTxt(NCpo) = TxtOutra_4: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Embalagemunitaria": CpoTxt(NCpo) = TxtEmbalagemUnitaria: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EnergiaEletrica": CpoTxt(NCpo) = TxtEnergiaEletrica: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Transporte": CpoTxt(NCpo) = TxtTransporte: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Telecomunicacao": CpoTxt(NCpo) = TxtTelecomunicacao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Reinf4020NatRend": CpoTxt(NCpo) = TxtReinf4020NatRend: CpoMas(NCpo) = "#####"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        VerificaOper (TxtCodigo)
        If (TipoVinculado <> 0) Then
            MsgBox "Tipo de Movimento " + TxtCodigo + " não pode ser removido por existir operações no superus vinculadas ao mesmo.", vbExclamation, "Atenção !!!"
            GoTo 3333
        End If
        SQL = " DELETE CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
3333
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadTipoMovimento(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(Trim(MascRet))
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = MSqlStr(CpoTxt(A))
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
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadTipoMovimento SET " + Chr(13)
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
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    Screen.MousePointer = vbHourglass
    SQL = "UPDATE CadTipoMovimento SET "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " UltimaAlteracao = " + MascRetSql
    SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    Screen.MousePointer = 0
    Exit Sub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção !!!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
End Sub
Private Sub VerificaOper(CodigoTipo As String)
    TipoVinculado = 0
    '***************************************************************************
    SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".LOJA" + Link
    SQL = SQL + " Where Codigointegracao = " + MSqlNum(CodigoTipo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons(0) <> 0) Then
        TipoVinculado = TipoVinculado + 1
    End If
    '***************************************************************************
    SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".Operacoes_Entradas" + Link
    SQL = SQL + " Where Codigointegracao = " + MSqlNum(CodigoTipo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons(0) <> 0) Then
        TipoVinculado = TipoVinculado + 1
    End If
    '***************************************************************************
    SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".Operacoes" + Link
    SQL = SQL + " Where Codigointegracao = " + MSqlNum(CodigoTipo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons(0) <> 0) Then
        TipoVinculado = TipoVinculado + 1
    End If
    '***************************************************************************
End Sub
Private Sub Limpa_Campos()
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    TxtCodigo = ""
    TxtNome = ""
    TxtVinculo = ""
    TxtGrupo = ""
    TxtSituacao = ""
    TxtSituacaoFe = ""
    TxtSituacaoFt = ""
    TxtContabilidade = ""
    TxtDebite = ""
    LblDebiteDescricao.Caption = ""
    TxtDCDefault = ""
    TxtConcatenaDeb = ""
    TxtIncidentePisCofins = ""
    TxtCredite = ""
    LblCrediteDescricao.Caption = ""
    TxtConcatenaCre = ""
    TxtCf = ""
    LblCFDescricao.Caption = ""
    TxtCC = ""
    LblCCDescricao.Caption = ""
    TxtCfopES = ""
    TxtCfop = ""
    TxtCfopSt = ""
    LblCfopDescricao.Caption = ""
    LblCfopSTDescricao.Caption = ""
    TxtIcms = ""
    TxtPis = ""
    TxtCofins = ""
    TxtIpi = ""
    TxtIrrf = ""
    TxtIss = ""
    TxtFiscalVista = ""
    LblFiscalVistaDescricao = ""
    TxtTipoPagamento = ""
    LblTipoPagamentoDescricao = ""
    TxtFcp = ""
    LblFcpDescricao = ""
    TxtFcpSt = ""
    LblFcpStDescricao = ""
    TxtDecreto = ""
    TxtCreditoPis = ""
    TxtCreditoPisPer = ""
    TxtCreditoCofins = ""
    TxtCreditoCofinsPer = ""
    TxtCstPis = ""
    TxtCstCofins = ""
    LblDecretoDescricao = ""
    TxtLivrosipi = ""
    TxtLivrosdip = ""
    TxtLivrosps = ""
    TxtLivrosm3 = ""
    TxtCusto = ""
    TxtVista = ""
    TxtPrazo = ""
    TxtComissao = ""
    TxtComissaoRemessa = ""
    TxtReceber = ""
    TxtFinanceiro = ""
    TxtCxPgto = ""
    TxtCxRecbto = ""
    TxtCaixa = ""
    TxtCaixaPosNeg = ""
    TxtCaixaReceber = ""
    TxtCaixaTransfBco = ""
    TxtCaixaTransfBcoDef = ""
    TxtCaixaTransfDif = ""
    TxtCaixaEstorno = ""
    TxtEstoquesaida = ""
    TxtEstoqueentrada = ""
    TxtEstoqueSaidaDv = ""
    TxtEstoqueEntradaDv = ""
    TxtEstoqueFat = ""
    TxtAjustaPrecoGems = ""
    TxtFaturaCusto = ""
    TxtEntradaCm = ""
    TxtOutra_1 = ""
    TxtOutra_2 = ""
    TxtOutra_3 = ""
    TxtDescDedut = ""
    TxtDescDedutDupl = ""
    TxtJurDesc = ""
    TxtOutra_4 = ""
    TxtEmbalagemUnitaria = ""
    TxtLivrosIcms = ""
    TxtPagar = ""
    TxtDevolucao = ""
    TxtFidelidade = ""
    TxtBonificacao = ""
    TxtBloqCompra = ""
    TxtDocumentoEspecie = ""
    TxtDocumentoEspecieRec = ""
    TxtEnergiaEletrica = ""
    TxtTransporte = ""
    TxtTelecomunicacao = ""
    TxtReinf4020NatRend = ""
    LblVinculoDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblIcmsDescricao.Caption = ""
    LblPisDescricao.Caption = ""
    LblCofinsDescricao.Caption = ""
    LblIpiDescricao.Caption = ""
    LblIrrfDescricao.Caption = ""
    LblIssDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
      If Not (Left(TxtCfopES, 1) = "E" Or Left(TxtCfopES, 1) = "S" Or Left(TxtCfopES, 1) = "X") Then TabNavegacao.Tab = 1: TxtCfopES.SetFocus: Exit Sub
      If TxtCfopSt = "" Then TabNavegacao.Tab = 1: TxtCfop = Mid(TxtCfop, 2)
      If TxtCodigo = "" Then TabNavegacao.Tab = 0: TxtCodigo.SetFocus: Exit Sub
      If TxtGrupo = "" Then TabNavegacao.Tab = 0: TxtGrupo.SetFocus: Exit Sub
      If TxtNome = "" Then TabNavegacao.Tab = 0: TxtNome.SetFocus: Exit Sub
      If TxtVinculo = "" Then TabNavegacao.Tab = 0: TxtVinculo.SetFocus: Exit Sub
    ' If CaixaEstorno = "" Then TabNavegacao.Tab = 2:TxtCaixaEstorno.SetFocus: Exit Sub
    ' If CaixaTransfBcoDef = "" Then TabNavegacao.Tab = 2:TxtCaixaTransfBcoDef.SetFocus: Exit Sub
    ' If CaixaTransfDif = "" Then TabNavegacao.Tab = 2:TxtCaixaTransfDif.SetFocus: Exit Sub
    ' If TxtBloqCompra = "" Then TabNavegacao.Tab = 2:TxtBloqCompra.SetFocus: Exit Sub
    ' If TxtBonificacao = "" Then TabNavegacao.Tab = 2:TxtBonificacao.SetFocus: Exit Sub
    ' If TxtCC = "" Then TabNavegacao.Tab = 0: TxtCC.SetFocus: Exit Sub
    ' If TxtCaixa = "" Then TabNavegacao.Tab = 2:TxtCaixa.SetFocus: Exit Sub
    ' If TxtCaixaPosNeg = "" Then TabNavegacao.Tab = 2:TxtCaixaPosNeg.SetFocus: Exit Sub
    ' If TxtCaixaReceber = "" Then TabNavegacao.Tab = 2:TxtCaixaReceber.SetFocus: Exit Sub
    ' If TxtCaixaTransfBco = "" Then TabNavegacao.Tab = 2:TxtCaixaTransfBco.SetFocus: Exit Sub
    ' If TxtCf = "" Then TabNavegacao.Tab = 0: TxtCf.SetFocus: Exit Sub
    ' If TxtCfop = "" Then TabNavegacao.Tab = 1:TxtCfop.SetFocus: Exit Sub
    ' If TxtCfopES = "" Then TabNavegacao.Tab = 1:TxtCfopES.SetFocus: Exit Sub
    ' If TxtCofins = "" Then TabNavegacao.Tab = 1:TxtCofins.SetFocus: Exit Sub
    ' If TxtComissaRemessa = "" Then TabNavegacao.Tab = 2:TxtComissaoRemessa.SetFocus: Exit Sub
    ' If TxtComissao = "" Then TabNavegacao.Tab = 2:TxtComissao.SetFocus: Exit Sub
    ' If TxtConcatenaCre = "" Then TabNavegacao.Tab = 0: TxtConcatenaCre.SetFocus: Exit Sub
    ' If TxtConcatenaDeb = "" Then TabNavegacao.Tab = 0: TxtConcatenaDeb.SetFocus: Exit Sub
    ' If TxtContabilidade = "" Then TabNavegacao.Tab = 0: TxtContabilidade.SetFocus: Exit Sub
    ' If TxtCredite = "" Then TabNavegacao.Tab = 0: TxtCredite.SetFocus: Exit Sub
    ' If TxtCreditoCofins = "" Then TabNavegacao.Tab = 0: TxtCreditoCofins.SetFocus: Exit Sub
    ' If TxtCreditoCofinsPer = "" Then TabNavegacao.Tab = 0: TxtCreditoCofinsPer.SetFocus: Exit Sub
    ' If TxtCreditoPis = "" Then TabNavegacao.Tab = 0: TxtCreditoPis.SetFocus: Exit Sub
    ' If TxtCreditoPisPer = "" Then TabNavegacao.Tab = 0: TxtCreditoPisPer.SetFocus: Exit Sub
    ' If TxtCusto = "" Then TabNavegacao.Tab = 2:TxtCusto.SetFocus: Exit Sub
    ' If TxtCxPgto = "" Then TabNavegacao.Tab = 2:TxtCxPgto.SetFocus: Exit Sub
    ' If TxtCxRecbto = "" Then TabNavegacao.Tab = 2:TxtCxRecbto.SetFocus: Exit Sub
    ' If TxtDCDefault = "" Then TabNavegacao.Tab = 0: TxtDCDefault.SetFocus: Exit Sub
    ' If TxtIncidentePisCofins = "" Then TabNavegacao.Tab = 0: TxtIncidentePisCofins.SetFocus: Exit Sub
    ' If TxtDebite = "" Then TabNavegacao.Tab = 0: TxtDebite.SetFocus: Exit Sub
    ' If TxtDecreto = "" Then TabNavegacao.Tab = 0: TxtDecreto.SetFocus: Exit Sub
    ' If TxtDescDedut = "" Then TabNavegacao.Tab = 2:TxtDescDedut.SetFocus: Exit Sub
    ' If TxtDescDedutDupl = "" Then TabNavegacao.Tab = 2:TxtDescDedutDupl.SetFocus: Exit Sub
    ' If TxtDevolucao = "" Then TabNavegacao.Tab = 2:TxtDevolucao.SetFocus: Exit Sub
    ' If TxtDocumentoEspecie = "" Then TabNavegacao.Tab = 2:TxtDocumentoEspecie.SetFocus: Exit Sub
    ' If TxtDocumentoEspecieRec = "" Then TabNavegacao.Tab = 2:TxtDocumentoEspecieRec.SetFocus: Exit Sub
    ' If TxtEmbalagemUnitaria = "" Then TabNavegacao.Tab = 2:TxtEmbalagemUnitaria.SetFocus: Exit Sub
    ' If TxtEstoqueEntradaDv = "" Then TabNavegacao.Tab = 2:TxtEstoqueEntradaDv.SetFocus: Exit Sub
    ' If TxtEstoqueFat = "" Then TabNavegacao.Tab = 2:TxtEstoqueFat.SetFocus: Exit Sub
    ' If TxtAjustaPrecoGems = "" Then TabNavegacao.Tab = 2:TxtAjustaPrecoGems.SetFocus: Exit Sub
    ' If TxtEstoqueSaidaDv = "" Then TabNavegacao.Tab = 2:TxtEstoqueSaidaDv.SetFocus: Exit Sub
    ' If TxtEstoqueentrada = "" Then TabNavegacao.Tab = 2:TxtEstoqueentrada.SetFocus: Exit Sub
    ' If TxtEstoquesaida = "" Then TabNavegacao.Tab = 2:TxtEstoquesaida.SetFocus: Exit Sub
    ' If TxtFaturaCusto = "" Then TabNavegacao.Tab = 2:TxtFaturaCusto.SetFocus: Exit Sub
    ' If TxtEntradaCm = "" Then TabNavegacao.Tab = 2:TxtEntradaCm.SetFocus: Exit Sub
    ' If TxtFidelidade = "" Then TabNavegacao.Tab = 2:TxtFidelidade.SetFocus: Exit Sub
    ' If TxtFinanceiro = "" Then TabNavegacao.Tab = 2:TxtFinanceiro.SetFocus: Exit Sub
    ' If TxtFiscalVista = "" Then TabNavegacao.Tab = 1:TxtFiscalVista.SetFocus: Exit Sub
    ' If TxtIcms = "" Then TabNavegacao.Tab = 1:TxtIcms.SetFocus: Exit Sub
    ' If TxtIss = "" Then TabNavegacao.Tab = 1:TxtIss.SetFocus: Exit Sub
    ' If TxtIpi = "" Then TabNavegacao.Tab = 1:TxtIpi.SetFocus: Exit Sub
    ' If TxtIrrf = "" Then TabNavegacao.Tab = 1:TxtIrrf.SetFocus: Exit Sub
    ' If TxtJurDesc = "" Then TabNavegacao.Tab = 2:TxtJurDesc.SetFocus: Exit Sub
    ' If TxtLivrosIcms = "" Then TabNavegacao.Tab = 2:TxtLivrosIcms.SetFocus: Exit Sub
    ' If TxtLivrosdip = "" Then TabNavegacao.Tab = 2:TxtLivrosdip.SetFocus: Exit Sub
    ' If TxtLivrosipi = "" Then TabNavegacao.Tab = 2:TxtLivrosipi.SetFocus: Exit Sub
    ' If TxtLivrosm3 = "" Then TabNavegacao.Tab = 2:TxtLivrosm3.SetFocus: Exit Sub
    ' If TxtLivrosps = "" Then TabNavegacao.Tab = 2:TxtLivrosps.SetFocus: Exit Sub
    ' If TxtOutra_1 = "" Then TabNavegacao.Tab = 2:TxtOutra_1.SetFocus: Exit Sub
    ' If TxtOutra_2 = "" Then TabNavegacao.Tab = 2:TxtOutra_2.SetFocus: Exit Sub
    ' If TxtOutra_3 = "" Then TabNavegacao.Tab = 2:TxtOutra_3.SetFocus: Exit Sub
    ' If TxtOutra_4 = "" Then TabNavegacao.Tab = 2:TxtOutra_4.SetFocus: Exit Sub
    ' If TxtPagar = "" Then TabNavegacao.Tab = 2:TxtPagar.SetFocus: Exit Sub
    ' If TxtPis = "" Then TabNavegacao.Tab = 1:TxtPis.SetFocus: Exit Sub
    ' If TxtPrazo = "" Then TabNavegacao.Tab = 2:TxtPrazo.SetFocus: Exit Sub
    ' If TxtReceber = "" Then TabNavegacao.Tab = 2:TxtReceber.SetFocus: Exit Sub
    ' If TxtSituacao = "" Then  TabNavegacao.Tab = 0: TxtSituacao.SetFocus: Exit Sub
    ' If TxtSituacaoFt = "" Then  TabNavegacao.Tab = 0: TxtSituacaoFt.SetFocus: Exit Sub
    ' If TxtTipoPagamento = "" Then TabNavegacao.Tab = 1:TxtTipoPagamento.SetFocus: Exit Sub
    ' If TxtFcp = "" Then TabNavegacao.Tab = 1:TxtFcp.SetFocus: Exit Sub
    ' If TxtFcpSt = "" Then TabNavegacao.Tab = 1:TxtFcpSt.SetFocus: Exit Sub
    ' If TxtVista = "" Then TabNavegacao.Tab = 2:TxtVista.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        On Error Resume Next
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptCodigo.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM CadTipoMovimento"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT Codigo FROM CadTipoMovimento ORDER BY Codigo"
        Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
        TblCadTipoMovimento.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        GeraRelatorio
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If Button.Key = "CmdGrupo" Then
        FrmCadTipoMovimentoGr.Show
        Unload Me
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
End Sub
Private Sub GeraRelatorio()
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "CadTipoMovimento.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CadTipoMovimento.rpt") Then Sql_CadTipoMovimento
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_CadTipoMovimento()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Contabilidade," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Debite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Credite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cfop," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Icms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Pis," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Ipi," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Irrf," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Inss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.LivrosIcms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.IncideNtePisCofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Iss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Fcp," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.FcpSt," + Chr(13)
    SQL = SQL + "     CadTipoMovimentoGr.Descricao" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_CadTipoMovimento CadTipoMovimento," + Chr(13)
    SQL = SQL + "      " + "T" + UsuarioCodigo + "_CadTipoMovimentoGr CadTipoMovimentoGr" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo = CadTipoMovimentoGr.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadTipoMovimento.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadTipoMovimento.MoveFirst
    Ler_Tabela
    Navega.Value = 0
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    On Error Resume Next
    If TblCadTipoMovimento.BOF Then Exit Sub
    TblCadTipoMovimento.MovePrevious
    If TblCadTipoMovimento.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    On Error Resume Next
    If TblCadTipoMovimento.EOF Then Exit Sub
    TblCadTipoMovimento.MoveNext
    If TblCadTipoMovimento.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblCadTipoMovimento.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao(Optional Valor As Integer = 0)
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
End Sub
Private Sub Navega_Change()
    NavegaPosicao
End Sub
Private Sub Navega_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Navega_Scroll()
    TblCadTipoMovimento.MoveFirst
    TblCadTipoMovimento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadTipoMovimento ORDER BY Codigo"
    Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
    TblCadTipoMovimento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadTipoMovimento ORDER BY Nome"
    Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
    TblCadTipoMovimento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    Tabela = "CadTipoMovimento"
    If Opcao = "I" Then
        TxtCodigo = PSqlRegDisp("CadTipoMovimento", , "001", "999")
    End If
    Set TblRegDisp = Nothing
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Codigo FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadTipoMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadTipoMovimento.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtCodigo.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtVinculo_GotFocus()
    MensStatusBar "[F1]-Grid"
    If TxtVinculo = "" And TxtCodigo <> "" Then
        TxtVinculo = TxtCodigo
    End If
    MensStatusBar "[F1]-Grid"
    TxtVinculo.SelStart = 0
    TxtVinculo.SelLength = Len(TxtVinculo)
    TxtVinculo.BackColor = &H80000016
End Sub
Private Sub TxtVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtVinculo
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtVinculo_LostFocus()
    MensStatusBar ""
    If Len(TxtVinculo) <> 0 Then
        MascTip = "###": MascCpo = TxtVinculo: Mascara: TxtVinculo = MascRet
    End If
    If TxtVinculo <> TxtCodigo Or Opcao = "A" Or Opcao = "R" Then
        DescricaoVinculo
    Else
        LblVinculoDescricao.Caption = TxtNome
    End If
    TxtVinculo.BackColor = &H80000005
End Sub
Private Sub DescricaoVinculo()
    If TxtVinculo = "" Then LblVinculoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Nome = TblCons("Nome")
        LblVinculoDescricao.Caption = Nome
    Else
        LblVinculoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtVinculo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtVinculo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSituacao_GotFocus()
    TxtSituacao.SelStart = 0
    TxtSituacao.SelLength = Len(TxtSituacao)
    TxtSituacao.BackColor = &H80000016
End Sub
Private Sub TxtSituacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSituacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtSituacao_LostFocus()
    If Not (TxtSituacao = "" Or TxtSituacao = "TR" Or TxtSituacao = "ST" Or TxtSituacao = "IS" Or TxtSituacao = "OU") Then
        MsgBox "Invalido !!!  Use apenas TR / ST / IS / OU", vbExclamation, "Atenção !!!"
        TxtSituacao.SetFocus
    End If
    TxtSituacao.BackColor = &H80000005
End Sub
Private Sub TxtSituacaoFe_DblClick()
    If Trim(TxtSituacaoFe) = "" Then TxtSituacaoFe = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtSituacaoFe) = "X" Then TxtSituacaoFe = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSituacaoFE_GotFocus()
    TxtSituacaoFe.SelStart = 0
    TxtSituacaoFe.SelLength = Len(TxtSituacaoFe)
    TxtSituacaoFe.BackColor = &H80000016
End Sub
Private Sub TxtSituacaoFE_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSituacaoFE_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtSituacaoFe_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSituacaoFE_LostFocus()
    TxtSituacaoFe.BackColor = &H80000005
End Sub
Private Sub TxtSituacaoFt_DblClick()
    If Trim(TxtSituacaoFt) = "" Then TxtSituacaoFt = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtSituacaoFt) = "X" Then TxtSituacaoFt = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSituacaoFt_GotFocus()
    TxtSituacaoFt.SelStart = 0
    TxtSituacaoFt.SelLength = Len(TxtSituacaoFt)
    TxtSituacaoFt.BackColor = &H80000016
End Sub
Private Sub TxtSituacaoFt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSituacaoFt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtSituacaoFt_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSituacaoFt_LostFocus()
    TxtSituacaoFt.BackColor = &H80000005
End Sub
Private Sub TxtGrupo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo.SelStart = 0
    TxtGrupo.SelLength = Len(TxtGrupo)
    TxtGrupo.BackColor = &H80000016
End Sub
Private Sub TxtGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo = ""
        FocoPoint = True
        Set Foco = Me.TxtGrupo
        Transfer = "": FrmGridCadTipoMovimentoGr.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtGrupo_LostFocus()
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        MascTip = "##": MascCpo = TxtGrupo: Mascara: TxtGrupo = MascRet
        DescricaoGrupo
    End If
    TxtGrupo.BackColor = &H80000005
End Sub
Private Sub DescricaoGrupo()
    If TxtGrupo = "" Then LblGrupoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimentoGr WHERE Codigo = " + MSqlStr(TxtGrupo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = TblCons("Descricao")
    Else
        LblGrupoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtGrupo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtGrupo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtContabilidade_Change()
    If TxtContabilidade = "X" Then
        LblHistorico.Visible = True
        TxtHistorico.Visible = True
        SQL = " SELECT Descricao FROM ContHistorico WHERE Codigo = " + MSqlStr("0" + TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtHistorico = MNull(TblCons("Descricao"))
        Else
            TxtHistorico = TxtNome
        End If
        Set TblCons = Nothing
    Else
        LblHistorico.Visible = False
        TxtHistorico.Visible = False
    End If
End Sub
Private Sub TxtContabilidade_DblClick()
    If Trim(TxtContabilidade) = "" Then TxtContabilidade = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtContabilidade) = "X" Then TxtContabilidade = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtContabilidade_GotFocus()
    TxtContabilidade.SelStart = 0
    TxtContabilidade.SelLength = Len(TxtContabilidade)
    TxtContabilidade.BackColor = &H80000016
End Sub
Private Sub TxtContabilidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtContabilidade_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilidade_LostFocus()
    TxtContabilidade.BackColor = &H80000005
End Sub
Private Sub TxtDebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebite.SelStart = 0
    TxtDebite.SelLength = Len(TxtDebite)
    TxtDebite.BackColor = &H80000016
End Sub
Private Sub TxtDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebite = ""
        FocoPoint = True
        Set Foco = Me.TxtDebite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebite_LostFocus()
    MensStatusBar ""
    If TxtDebite <> "" Then
        If Len(TxtDebite) <= 7 Then
            MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = Right(MascRet, 7)
            SQL = " SELECT Classificacao FROM ContPlano WHERE Redutor = " + MSqlStr(TxtDebite)
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtDebite = MNull(TblCons("Classificacao"))
            End If
            Set TblCons = Nothing
        End If
        MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
        DescricaoDebite
    Else
        LblDebiteDescricao.Caption = ""
    End If
    TxtDebite.BackColor = &H80000005
    AnalisaGrupo
End Sub
Private Sub DescricaoDebite()
    LblDebiteDescricao.Caption = ""
    Redutor = Replace(TxtDebite, "00000-0", "")
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + MSqlStr(Redutor)
    SQL = SQL + " AND   Empresa = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteDescricao.Caption = TblCons("Descricao")
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If LblDebiteDescricao.Caption = "" Then
        TxtDebite.ForeColor = &HC0&
    Else
        TxtDebite.ForeColor = &H80000008
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        If Mid(TxtDebite, 12, 1) <> "-" Then TxtDebite.SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
End Sub
Private Sub TxtDCDefault_DblClick()
    If Trim(TxtDCDefault) = "" Then TxtDCDefault = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtDCDefault) = "X" Then TxtDCDefault = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDCDefault_GotFocus()
    TxtDCDefault.SelStart = 0
    TxtDCDefault.SelLength = Len(TxtDCDefault)
    TxtDCDefault.BackColor = &H80000016
End Sub
Private Sub TxtDCDefault_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDCDefault_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDCDefault_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDCDefault_LostFocus()
    TxtDCDefault.BackColor = &H80000005
End Sub
Private Sub TxtIncidentePisCofins_DblClick()
    If Trim(TxtIncidentePisCofins) = "" Then TxtIncidentePisCofins = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtIncidentePisCofins) = "X" Then TxtIncidentePisCofins = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtIncidentePisCofins_GotFocus()
    TxtIncidentePisCofins.SelStart = 0
    TxtIncidentePisCofins.SelLength = Len(TxtIncidentePisCofins)
    TxtIncidentePisCofins.BackColor = &H80000016
End Sub
Private Sub TxtIncidentePisCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIncidentePisCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtIncidentePisCofins_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIncidentePisCofins_LostFocus()
    TxtIncidentePisCofins.BackColor = &H80000005
End Sub
Private Sub TxtConcatenaDeb_DblClick()
    If Trim(TxtConcatenaDeb) = "" Then TxtConcatenaDeb = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtConcatenaDeb) = "X" Then TxtConcatenaDeb = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConcatenaDeb_GotFocus()
    TxtConcatenaDeb.SelStart = 0
    TxtConcatenaDeb.SelLength = Len(TxtConcatenaDeb)
    TxtConcatenaDeb.BackColor = &H80000016
End Sub
Private Sub TxtConcatenaDeb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConcatenaDeb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtConcatenaDeb_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConcatenaDeb_LostFocus()
    TxtConcatenaDeb.BackColor = &H80000005
End Sub
Private Sub TxtCredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCredite.SelStart = 0
    TxtCredite.SelLength = Len(TxtCredite)
    TxtCredite.BackColor = &H80000016
End Sub
Private Sub TxtCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCredite = ""
        FocoPoint = True
        Set Foco = Me.TxtCredite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredite_LostFocus()
    MensStatusBar ""
    If TxtCredite <> "" Then
        If Len(TxtCredite) <= 7 Then
            MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = Right(MascRet, 7)
            SQL = " SELECT Classificacao FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCredite)
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtCredite = MNull(TblCons("Classificacao"))
            End If
            Set TblCons = Nothing
        End If
        MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
        DescricaoCredite
    Else
        LblCrediteDescricao.Caption = ""
    End If
    TxtCredite.BackColor = &H80000005
    AnalisaGrupo
End Sub
Private Sub DescricaoCredite()
    LblCrediteDescricao.Caption = ""
    Redutor = Replace(TxtCredite, "00000-0", "")
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + MSqlStr(Redutor)
    SQL = SQL + " AND   Empresa = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteDescricao.Caption = TblCons("Descricao")
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If LblCrediteDescricao.Caption = "" Then
        TxtCredite.ForeColor = &HC0&
    Else
        TxtCredite.ForeColor = &H80000008
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        If Mid(TxtCredite, 12, 1) <> "-" Then TxtCredite.SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
End Sub
Private Sub AnalisaGrupo()
    If Right(TxtDebite, 7) = "00000-0" Then
       SQL = "SELECT * FROM ContTxRxGrupo"
       Set TblConsGr = AbreTabela.SqlSELECT(SQL)
       If Not (TblConsGr.EOF) Then
            For A_Tab = 1 To 10
                 Grupo = TblConsGr("Grupo" + PFormat(A_Tab, "##"))
                 If MVal(Grupo) <> 0 Then
                    If Left(TxtDebite, 6) = Grupo Then
                         TxtDebite.ForeColor = &H80000008
                         LblDebiteDescricao.ForeColor = &H80000008
                         GoTo 1000
                    End If
                 End If
            Next A_Tab
       End If
    Else
        TxtDebite.ForeColor = &H80000008
        LblDebiteDescricao.ForeColor = &H80000008
        GoTo 1000
    End If
    TxtDebite.ForeColor = &HC0&
    LblDebiteDescricao.ForeColor = &HC0&
1000
    If Right(TxtCredite, 7) = "00000-0" Then
       SQL = "SELECT * FROM ContTxRxGrupo"
       Set TblConsGr = AbreTabela.SqlSELECT(SQL)
       If Not (TblConsGr.EOF) Then
            For A_Tab = 1 To 10
                 Grupo = TblConsGr("Grupo" + PFormat(A_Tab, "##"))
                 If MVal(Grupo) <> 0 Then
                    If Left(TxtCredite, 6) = Grupo Then
                         TxtCredite.ForeColor = &H80000008
                         LblCrediteDescricao.ForeColor = &H80000008
                         GoTo 2000
                    End If
                 End If
            Next A_Tab
       End If
    Else
        TxtCredite.ForeColor = &H80000008
        LblCrediteDescricao.ForeColor = &H80000008
        GoTo 2000
    End If
    TxtCredite.ForeColor = &HC0&
    LblCrediteDescricao.ForeColor = &HC0&
2000
    If Len(Trim(LblDebiteDescricao.Caption)) = 0 Then
        TxtDebite.ForeColor = &HC0&
        LblDebiteDescricao.ForeColor = &HC0&
    End If
    If Len(Trim(LblCrediteDescricao.Caption)) = 0 Then
        TxtCredite.ForeColor = &HC0&
        LblCrediteDescricao.ForeColor = &HC0&
    End If
    If TxtDebite = "00000000000-0" Then LblDebiteDescricao = "DEBITOS MULTIPLOS": TxtDebite.ForeColor = &H80000008: LblDebiteDescricao.ForeColor = &H80000008
    If TxtCredite = "00000000000-0" Then LblCrediteDescricao = "CREDITOS MULTIPLOS": TxtCredite.ForeColor = &H80000008: LblCrediteDescricao.ForeColor = &H80000008
End Sub
Private Sub TxtConcatenaCre_DblClick()
    If Trim(TxtConcatenaCre) = "" Then TxtConcatenaCre = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtConcatenaCre) = "X" Then TxtConcatenaCre = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConcatenaCre_GotFocus()
    TxtConcatenaCre.SelStart = 0
    TxtConcatenaCre.SelLength = Len(TxtConcatenaCre)
    TxtConcatenaCre.BackColor = &H80000016
End Sub
Private Sub TxtConcatenaCre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConcatenaCre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtConcatenaCre_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConcatenaCre_LostFocus()
    TxtConcatenaCre.BackColor = &H80000005
End Sub
Private Sub TxtCreditoPis_GotFocus()
    TxtCreditoPis.SelStart = 0
    TxtCreditoPis.SelLength = Len(TxtCreditoPis)
    TxtCreditoPis.BackColor = &H80000016
End Sub
Private Sub TxtCreditoPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("4") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoPis_LostFocus()
    TxtCreditoPis.BackColor = &H80000005
    If TxtCreditoPis = "" Then TxtCreditoCofins = "": TxtCreditoCofinsPer = "0,00"
    If TxtCreditoPis <> "1" Then TxtCreditoPisPer = "0,00"
    TxtCreditoCofins = TxtCreditoPis
End Sub
Private Sub TxtCreditoPisPer_GotFocus()
    TxtCreditoPisPer.SelStart = 0
    TxtCreditoPisPer.SelLength = Len(TxtCreditoPisPer)
    TxtCreditoPisPer.BackColor = &H80000016
End Sub
Private Sub TxtCreditoPisPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoPisPer_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoPisPer_LostFocus()
    TxtCreditoPisPer.BackColor = &H80000005
    If Len(TxtCreditoPisPer) <> 0 Then
        If TxtCreditoPis <> "1" Then TxtCreditoPisPer = "0,00"
        MascTip = "9#,##": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
    End If
End Sub
Private Sub TxtCstPis_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCstPis.SelStart = 0
    TxtCstPis.SelLength = Len(TxtCstPis)
    TxtCstPis.BackColor = &H80000016
End Sub
Private Sub TxtCstPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstPis = ""
        FocoPoint = True
        Set Foco = Me.TxtCstPis
        Transfer = "": FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCstPis_LostFocus()
    MensStatusBar ""
    If Len(TxtCstPis) <> 0 Then
        MascTip = "##": MascCpo = TxtCstPis: Mascara: TxtCstPis = MascRet
        DescricaoCstPis
    End If
    TxtCstPis.BackColor = &H80000005
End Sub
Private Sub DescricaoCstPis()
    If TxtCstPis = "" Then LblCstPisDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Descricao"), vbApplicationModal, "Cst Pis !!!"
    Else
        LblCstPisDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCstPis <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtCstPis.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCreditoCofins_GotFocus()
    TxtCreditoCofins.SelStart = 0
    TxtCreditoCofins.SelLength = Len(TxtCreditoCofins)
    TxtCreditoCofins.BackColor = &H80000016
End Sub
Private Sub TxtCreditoCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("4") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoCofins_LostFocus()
    TxtCreditoCofins.BackColor = &H80000005
    If TxtCreditoCofins = "" Then TxtCreditoPis = "": TxtCreditoPisPer = "0,00"
    If TxtCreditoCofins <> "1" Then TxtCreditoCofinsPer = "0,00"
End Sub
Private Sub TxtCreditoCofinsPer_GotFocus()
    TxtCreditoCofinsPer.SelStart = 0
    TxtCreditoCofinsPer.SelLength = Len(TxtCreditoCofinsPer)
    TxtCreditoCofinsPer.BackColor = &H80000016
End Sub
Private Sub TxtCreditoCofinsPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtCreditoCofinsPer_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoCofinsPer_LostFocus()
    TxtCreditoCofinsPer.BackColor = &H80000005
    If Len(TxtCreditoCofinsPer) <> 0 Then
        If TxtCreditoCofins <> "1" Then TxtCreditoCofinsPer = "0,00"
        MascTip = "9#,##": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
    End If
End Sub
Private Sub TxtCstCofins_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCstCofins.SelStart = 0
    TxtCstCofins.SelLength = Len(TxtCstCofins)
    TxtCstCofins.BackColor = &H80000016
End Sub
Private Sub TxtCstCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstCofins = ""
        FocoPoint = True
        Set Foco = Me.TxtCstCofins
        Transfer = "": FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCstCofins_LostFocus()
    MensStatusBar ""
    If Len(TxtCstCofins) <> 0 Then
        MascTip = "##": MascCpo = TxtCstCofins: Mascara: TxtCstCofins = MascRet
        DescricaoCstCofins
    End If
    TxtCstCofins.BackColor = &H80000005
End Sub
Private Sub DescricaoCstCofins()
    If TxtCstCofins = "" Then LblCstCofinsDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Descricao"), vbApplicationModal, "Cst Cofins !!!"
    Else
        LblCstCofinsDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCstCofins <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtCstCofins.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCf.SelStart = 0
    TxtCf.SelLength = Len(TxtCf)
    TxtCf.BackColor = &H80000016
End Sub
Private Sub TxtCf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCf = ""
        FocoPoint = True
        Set Foco = Me.TxtCf
        FrmGridCadBancoCf.Show
    End If
End Sub
Private Sub TxtCf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCf_LostFocus()
    MensStatusBar ""
    If TxtCodigo <> "" Then MascTip = "#######": MascCpo = TxtCf: Mascara: TxtCf = MascRet
    DescricaoCF
    TxtCf.BackColor = &H80000005
End Sub
Private Sub DescricaoCF()
    If TxtCf = "" Then LblCFDescricao.Caption = "": Exit Sub
    On Error Resume Next
    SQL = " SELECT * FROM CadBancoCF WHERE Codigo = " + MSqlStr(TxtCf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCFDescricao.Caption = TblCons("Nome")
    Else
        LblCFDescricao.Caption = ""
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCC_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCC.SelStart = 0
    TxtCC.SelLength = Len(TxtCC)
    TxtCC.BackColor = &H80000016
End Sub
Private Sub TxtCC_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCC = ""
        FocoPoint = True
        Set Foco = Me.TxtCC
        FrmGridCadCCusto.Show
    End If
End Sub
Private Sub TxtCC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCC_LostFocus()
    MensStatusBar ""
    If TxtCodigo <> "" Then MascTip = "#####": MascCpo = TxtCC: Mascara: TxtCC = MascRet
    DescricaoCC
    TxtCC.BackColor = &H80000005
End Sub
Private Sub DescricaoCC()
    If TxtCC = "" Then LblCCDescricao.Caption = "": Exit Sub
    On Error Resume Next
    SQL = " SELECT * FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCC)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCCDescricao.Caption = TblCons("Nome")
    Else
        LblCCDescricao.Caption = ""
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistorico_GotFocus()
    TxtHistorico.SelStart = 0
    TxtHistorico.SelLength = Len(TxtHistorico)
    TxtHistorico.BackColor = &H80000016
End Sub
Private Sub TxtHistorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
End Sub
Private Sub TxtCfopES_GotFocus()
    TxtCfopES.SelStart = 0
    TxtCfopES.SelLength = Len(TxtCfopES)
    TxtCfopES.BackColor = &H80000016
End Sub
Private Sub TxtCfopES_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfopES_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfopES_LostFocus()
    TxtCfopES.BackColor = &H80000005
    If TxtCfopES = "X" Then
        TxtCfop = "000": DescricaoLivCfop
        TxtCfopSt = "000": DescricaoLivCfopSt
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    MensStatusBar ""
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
    TxtCfop.BackColor = &H80000005
    DescricaoLivCfop
End Sub
Private Sub DescricaoLivCfop()
    If TxtCfop = "" Then LblCfopDescricao.Caption = "": Exit Sub
    If Len(TxtCfop) > 3 Then TxtCfop = Right(TxtCfop, 3)
    If TxtCfopES = "E" Then
        CodigoCfop = "1" + TxtCfop
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfop)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopDescricao.Caption = TblCons("Nome")
        Else
            LblCfopDescricao.Caption = ""
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopES = "S" Then
        CodigoCfop = "5" + TxtCfop
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfop)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopDescricao.Caption = TblCons("Nome")
        Else
            LblCfopDescricao.Caption = ""
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopES = "X" Then
        CodigoCfop = "1" + TxtCfop
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfop)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopDescricao.Caption = TblCons("Nome")
        Else
            LblCfopDescricao.Caption = ""
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        CodigoCfop = "5" + TxtCfop
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfop)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblIcmsDescricao.Caption = LblIcmsDescricao.Caption + " " + TblCons("Nome")
        End If
        Set TblCons = Nothing
    End If
    If TxtCfop = "000" Then
        CodigoCfop = "0" + TxtCfop
        SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(CodigoCfop)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopDescricao.Caption = LblCfopDescricao.Caption + " " + TblCons("Nome")
        End If
        Set TblCons = Nothing
    End If
    If Trim(LblCfopDescricao.Caption) = "" Then LblCfopDescricao = "CFOP INVALIDO Não Cadastrado"
End Sub
Private Sub TxtCfopSt_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfopSt.SelStart = 0
    TxtCfopSt.SelLength = Len(TxtCfopSt)
    TxtCfopSt.BackColor = &H80000016
End Sub
Private Sub TxtCfopSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfopSt = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
End Sub
Private Sub TxtCfopSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfopSt_LostFocus()
    MensStatusBar ""
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtCfopSt: Mascara: TxtCfopSt = MascRet
    TxtCfopSt.BackColor = &H80000005
    DescricaoLivCfopSt
End Sub
Private Sub DescricaoLivCfopSt()
    If TxtCfopSt = "" Then LblCfopSTDescricao.Caption = "": Exit Sub
    If Len(TxtCfopSt) > 3 Then TxtCfopSt = Right(TxtCfopSt, 3)
    If TxtCfopES = "E" Then
        CodigoCfopSt = "1" + TxtCfopSt
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopSTDescricao.Caption = TblCons("Nome")
        Else
            LblCfopSTDescricao.Caption = ""
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopES = "S" Then
        CodigoCfopSt = "5" + TxtCfopSt
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopSTDescricao.Caption = TblCons("Nome")
        Else
            LblCfopSTDescricao.Caption = ""
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopES = "X" Then
        CodigoCfopSt = "1" + TxtCfopSt
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopSTDescricao.Caption = TblCons("Nome")
        Else
            LblCfopSTDescricao.Caption = ""
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        CodigoCfopSt = "5" + TxtCfopSt
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblIcmsDescricao.Caption = LblIcmsDescricao.Caption + " " + TblCons("Nome")
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopSt = "000" Then
        CodigoCfopSt = "0" + TxtCfopSt
        SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopSTDescricao.Caption = LblCfopSTDescricao.Caption + " " + TblCons("Nome")
        End If
        Set TblCons = Nothing
    End If
    If Trim(LblCfopSTDescricao.Caption) = "" Then LblCfopSTDescricao = "CFOP INVALIDO Não Cadastrado"
End Sub
Private Sub TxtIcms_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIcms = ""
        FocoPoint = True
        Set Foco = Me.TxtIcms
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
    DescricaoIcms
End Sub
Private Sub DescricaoIcms()
    If TxtIcms = "" Then LblIcmsDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtIcms)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblIcmsDescricao.Caption = TblCons("Nome")
    Else
        LblIcmsDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtIcms <> "" Then
                MsgBox "Não Cadastrado Tipo de ICMS", vbExclamation, "Atenção !!!"
                TxtIcms = ""
                TxtIcms.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPis_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPis.SelStart = 0
    TxtPis.SelLength = Len(TxtPis)
    TxtPis.BackColor = &H80000016
End Sub
Private Sub TxtPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPis = ""
        FocoPoint = True
        Set Foco = Me.TxtPis
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPis_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtPis: Mascara: TxtPis = MascRet
    DescricaoPis
    TxtPis.BackColor = &H80000005
End Sub
Private Sub DescricaoPis()
    If TxtPis = "" Then LblPisDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPisDescricao.Caption = TblCons("Nome")
    Else
        LblPisDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtPis <> "" Then
                MsgBox "Não Cadastrado Tipo de PIS", vbExclamation, "Atenção !!!"
                TxtPis = ""
                TxtPis.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCofins_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCofins.SelStart = 0
    TxtCofins.SelLength = Len(TxtCofins)
    TxtCofins.BackColor = &H80000016
End Sub
Private Sub TxtCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCofins = ""
        FocoPoint = True
        Set Foco = Me.TxtCofins
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCofins_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtCofins: Mascara: TxtCofins = MascRet
    DescricaoCofins
    TxtCofins.BackColor = &H80000005
End Sub
Private Sub DescricaoCofins()
    If TxtCofins = "" Then LblCofinsDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCofinsDescricao.Caption = TblCons("Nome")
    Else
        LblCofinsDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCofins <> "" Then
                MsgBox "Não Cadastrado Tipo de COFINS", vbExclamation, "Atenção !!!"
                TxtCofins = ""
                TxtCofins.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIpi_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIpi.SelStart = 0
    TxtIpi.SelLength = Len(TxtIpi)
    TxtIpi.BackColor = &H80000016
End Sub
Private Sub TxtIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIpi = ""
        FocoPoint = True
        Set Foco = Me.TxtIpi
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpi_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtIpi: Mascara: TxtIpi = MascRet
    DescricaoIpi
    TxtIpi.BackColor = &H80000005
End Sub
Private Sub DescricaoIpi()
    If TxtIpi = "" Then LblIpiDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtIpi)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblIpiDescricao.Caption = TblCons("Nome")
    Else
        LblIpiDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtIpi <> "" Then
                MsgBox "Não Cadastrado Tipo de IPI", vbExclamation, "Atenção !!!"
                TxtIpi = ""
                TxtIpi.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIrrf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIrrf.SelStart = 0
    TxtIrrf.SelLength = Len(TxtIrrf)
    TxtIrrf.BackColor = &H80000016
End Sub
Private Sub TxtIrrf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIrrf = ""
        FocoPoint = True
        Set Foco = Me.TxtIrrf
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtIrrf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIrrf_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtIrrf: Mascara: TxtIrrf = MascRet
    DescricaoIrrf
    TxtIrrf.BackColor = &H80000005
End Sub
Private Sub DescricaoIrrf()
    If TxtIrrf = "" Then LblIrrfDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtIrrf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblIrrfDescricao.Caption = TblCons("Nome")
    Else
        LblIrrfDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtIrrf <> "" Then
                MsgBox "Não Cadastrado Tipo de IRRF", vbExclamation, "Atenção !!!"
                TxtIrrf = ""
                TxtIrrf.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIss_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIss.SelStart = 0
    TxtIss.SelLength = Len(TxtIss)
    TxtIss.BackColor = &H80000016
End Sub
Private Sub TxtIss_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIss = ""
        FocoPoint = True
        Set Foco = Me.TxtIss
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtIss_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIss_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtIss: Mascara: TxtIss = MascRet
    DescricaoIss
    TxtIss.BackColor = &H80000005
End Sub
Private Sub DescricaoIss()
    If TxtIss = "" Then LblIssDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtIss)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblIssDescricao.Caption = TblCons("Nome")
    Else
        LblIssDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtIss <> "" Then
                MsgBox "Não Cadastrado Tipo de Iss", vbExclamation, "Atenção !!!"
                TxtIss = ""
                TxtIss.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFiscalVista_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFiscalVista.SelStart = 0
    TxtFiscalVista.SelLength = Len(TxtFiscalVista)
    TxtFiscalVista.BackColor = &H80000016
End Sub
Private Sub TxtFiscalVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFiscalVista = ""
        FocoPoint = True
        Set Foco = Me.TxtFiscalVista
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtFiscalVista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFiscalVista_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtFiscalVista: Mascara: TxtFiscalVista = MascRet
    TxtFiscalVista.BackColor = &H80000005
    DescricaoFiscalVista
End Sub
Private Sub DescricaoFiscalVista()
    If TxtFiscalVista = "" Then LblFiscalVistaDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtFiscalVista)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFiscalVistaDescricao.Caption = TblCons("Nome")
    Else
        LblFiscalVistaDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtFiscalVista <> "" Then
                MsgBox "Não Cadastrado Tipo de Fornecedores a Vista", vbExclamation, "Atenção !!!"
                TxtFiscalVista = ""
                TxtFiscalVista.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipopagamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoPagamento.SelStart = 0
    TxtTipoPagamento.SelLength = Len(TxtTipoPagamento)
    TxtTipoPagamento.BackColor = &H80000016
End Sub
Private Sub TxtTipopagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoPagamento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoPagamento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtTipopagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipopagamento_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtTipoPagamento: Mascara: TxtTipoPagamento = MascRet
    TxtTipoPagamento.BackColor = &H80000005
    DescricaoTipopagamento
End Sub
Private Sub DescricaoTipopagamento()
    If TxtTipoPagamento = "" Then LblTipoPagamentoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoPagamento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoPagamentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoPagamentoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtTipoPagamento <> "" Then
                MsgBox "Não Cadastrado Tipo de Pagamento", vbExclamation, "Atenção !!!"
                TxtTipoPagamento = ""
                TxtTipoPagamento.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFcp_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFcp.SelStart = 0
    TxtFcp.SelLength = Len(TxtFcp)
    TxtFcp.BackColor = &H80000016
End Sub
Private Sub TxtFcp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFcp = ""
        FocoPoint = True
        Set Foco = Me.TxtFcp
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtFcp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFcp_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtFcp: Mascara: TxtFcp = MascRet
    TxtFcp.BackColor = &H80000005
    DescricaoFcp
End Sub
Private Sub DescricaoFcp()
    If TxtFcp = "" Then LblFcpDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtFcp)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFcpDescricao.Caption = TblCons("Nome")
    Else
        LblFcpDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtFcp <> "" Then
                MsgBox "Não Cadastrado Tipo de Fcp", vbExclamation, "Atenção !!!"
                TxtFcp = ""
                TxtFcp.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFcpSt_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFcpSt.SelStart = 0
    TxtFcpSt.SelLength = Len(TxtFcpSt)
    TxtFcpSt.BackColor = &H80000016
End Sub
Private Sub TxtFcpSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFcpSt = ""
        FocoPoint = True
        Set Foco = Me.TxtFcpSt
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
End Sub
Private Sub TxtFcpSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFcpSt_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtFcpSt: Mascara: TxtFcpSt = MascRet
    TxtFcpSt.BackColor = &H80000005
    DescricaoFcpSt
End Sub
Private Sub DescricaoFcpSt()
    If TxtFcpSt = "" Then LblFcpStDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtFcpSt)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFcpStDescricao.Caption = TblCons("Nome")
    Else
        LblFcpStDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtFcpSt <> "" Then
                MsgBox "Não Cadastrado Tipo de Pagamento", vbExclamation, "Atenção !!!"
                TxtFcpSt = ""
                TxtFcpSt.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDecreto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDecreto.SelStart = 0
    TxtDecreto.SelLength = Len(TxtDecreto)
    TxtDecreto.BackColor = &H80000016
End Sub
Private Sub TxtDecreto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtDecreto
        FrmGridLivDepartamento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDecreto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDecreto_LostFocus()
    If TxtCodigo <> "" Then MascTip = "####": MascCpo = TxtDecreto: Mascara: TxtDecreto = MascRet
    TxtDecreto.BackColor = &H80000005
    DescricaoDecreto
End Sub
Private Sub DescricaoDecreto()
    If MVal(TxtDecreto) = 0 Then LblDecretoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM LivDepartamento WHERE  Departamento = " + MSqlStr(TxtDecreto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDecretoDescricao.Caption = TblCons("Descricao")
    Else
        LblDecretoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtDecreto <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtDecreto.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLivrosipi_DblClick()
    If Trim(TxtLivrosipi) = "" Then TxtLivrosipi = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLivrosipi) = "X" Then TxtLivrosipi = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosipi_GotFocus()
    TxtLivrosipi.SelStart = 0
    TxtLivrosipi.SelLength = Len(TxtLivrosipi)
    TxtLivrosipi.BackColor = &H80000016
End Sub
Private Sub TxtLivrosipi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivrosipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosipi_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosipi_LostFocus()
    TxtLivrosipi.BackColor = &H80000005
End Sub
Private Sub TxtLivrosdip_DblClick()
    If Trim(TxtLivrosdip) = "" Then TxtLivrosdip = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLivrosdip) = "X" Then TxtLivrosdip = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosdip_GotFocus()
    TxtLivrosdip.SelStart = 0
    TxtLivrosdip.SelLength = Len(TxtLivrosdip)
    TxtLivrosdip.BackColor = &H80000016
End Sub
Private Sub TxtLivrosdip_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivrosdip_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosdip_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosdip_LostFocus()
    TxtLivrosdip.BackColor = &H80000005
End Sub
Private Sub TxtLivrosps_DblClick()
    If Trim(TxtLivrosps) = "" Then TxtLivrosps = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLivrosps) = "X" Then TxtLivrosps = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosps_GotFocus()
    TxtLivrosps.SelStart = 0
    TxtLivrosps.SelLength = Len(TxtLivrosps)
    TxtLivrosps.BackColor = &H80000016
End Sub
Private Sub TxtLivrosps_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivrosps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosps_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosps_LostFocus()
    TxtLivrosps.BackColor = &H80000005
End Sub
Private Sub TxtLivrosm3_DblClick()
    If Trim(TxtLivrosm3) = "" Then TxtLivrosm3 = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLivrosm3) = "X" Then TxtLivrosm3 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosm3_GotFocus()
    TxtLivrosm3.SelStart = 0
    TxtLivrosm3.SelLength = Len(TxtLivrosm3)
    TxtLivrosm3.BackColor = &H80000016
End Sub
Private Sub TxtLivrosm3_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivrosm3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosm3_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosm3_LostFocus()
    TxtLivrosm3.BackColor = &H80000005
End Sub
Private Sub TxtCusto_DblClick()
    If Trim(TxtCusto) = "" Then TxtCusto = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCusto) = "X" Then TxtCusto = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCusto_GotFocus()
    TxtCusto.SelStart = 0
    TxtCusto.SelLength = Len(TxtCusto)
    TxtCusto.BackColor = &H80000016
End Sub
Private Sub TxtCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCusto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCusto_LostFocus()
    TxtCusto.BackColor = &H80000005
End Sub
Private Sub TxtVista_DblClick()
    If Trim(TxtVista) = "" Then TxtVista = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtVista) = "X" Then TxtVista = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtVista_GotFocus()
    TxtVista.SelStart = 0
    TxtVista.SelLength = Len(TxtVista)
    TxtVista.BackColor = &H80000016
End Sub
Private Sub TxtVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtVista_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVista_LostFocus()
    TxtVista.BackColor = &H80000005
End Sub
Private Sub TxtPrazo_DblClick()
    If Trim(TxtPrazo) = "" Then TxtPrazo = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtPrazo) = "X" Then TxtPrazo = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPrazo_GotFocus()
    TxtPrazo.SelStart = 0
    TxtPrazo.SelLength = Len(TxtPrazo)
    TxtPrazo.BackColor = &H80000016
End Sub
Private Sub TxtPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPrazo_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazo_LostFocus()
    TxtPrazo.BackColor = &H80000005
End Sub
Private Sub TxtComissao_DblClick()
    If Trim(TxtComissao) = "" Then TxtComissao = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtComissao) = "X" Then TxtComissao = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComissao_GotFocus()
    TxtComissao.SelStart = 0
    TxtComissao.SelLength = Len(TxtComissao)
    TxtComissao.BackColor = &H80000016
End Sub
Private Sub TxtComissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtComissao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissao_LostFocus()
    TxtComissao.BackColor = &H80000005
End Sub
Private Sub TxtComissaoRemessa_DblClick()
    If Trim(TxtComissaoRemessa) = "" Then TxtComissaoRemessa = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtComissaoRemessa) = "X" Then TxtComissaoRemessa = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComissaoRemessa_GotFocus()
    TxtComissaoRemessa.SelStart = 0
    TxtComissaoRemessa.SelLength = Len(TxtComissaoRemessa)
    TxtComissaoRemessa.BackColor = &H80000016
End Sub
Private Sub TxtComissaoRemessa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComissaoRemessa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtComissaoRemessa_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissaoRemessa_LostFocus()
    TxtComissaoRemessa.BackColor = &H80000005
End Sub
Private Sub TxtReceber_DblClick()
    If Trim(TxtReceber) = "" Then TxtReceber = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtReceber) = "X" Then TxtReceber = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtReceber_GotFocus()
    TxtReceber.SelStart = 0
    TxtReceber.SelLength = Len(TxtReceber)
    TxtReceber.BackColor = &H80000016
End Sub
Private Sub TxtReceber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtReceber_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtReceber_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReceber_LostFocus()
    TxtReceber.BackColor = &H80000005
End Sub
Private Sub TxtFinanceiro_DblClick()
    If Trim(TxtFinanceiro) = "" Then TxtFinanceiro = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtFinanceiro) = "X" Then TxtFinanceiro = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFinanceiro_GotFocus()
    TxtFinanceiro.SelStart = 0
    TxtFinanceiro.SelLength = Len(TxtFinanceiro)
    TxtFinanceiro.BackColor = &H80000016
End Sub
Private Sub TxtFinanceiro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFinanceiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFinanceiro_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinanceiro_LostFocus()
    TxtFinanceiro.BackColor = &H80000005
End Sub
Private Sub TxtCxPgto_DblClick()
    If Trim(TxtCxPgto) = "" Then TxtCxPgto = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCxPgto) = "X" Then TxtCxPgto = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCxPgto_GotFocus()
    TxtCxPgto.SelStart = 0
    TxtCxPgto.SelLength = Len(TxtCxPgto)
    TxtCxPgto.BackColor = &H80000016
End Sub
Private Sub TxtCxPgto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCxPgto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCxPgto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCxPgto_LostFocus()
    TxtCxPgto.BackColor = &H80000005
End Sub
Private Sub TxtCxRecbto_DblClick()
    If Trim(TxtCxRecbto) = "" Then TxtCxRecbto = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCxRecbto) = "X" Then TxtCxRecbto = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCxRecbto_GotFocus()
    TxtCxRecbto.SelStart = 0
    TxtCxRecbto.SelLength = Len(TxtCxRecbto)
    TxtCxRecbto.BackColor = &H80000016
End Sub
Private Sub TxtCxRecbto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCxRecbto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCxRecbto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCxRecbto_LostFocus()
    TxtCxRecbto.BackColor = &H80000005
End Sub
Private Sub TxtCaixa_DblClick()
    If Trim(TxtCaixa) = "" Then TxtCaixa = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCaixa) = "X" Then TxtCaixa = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixa_GotFocus()
    TxtCaixa.SelStart = 0
    TxtCaixa.SelLength = Len(TxtCaixa)
    TxtCaixa.BackColor = &H80000016
End Sub
Private Sub TxtCaixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixa_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixa_LostFocus()
    TxtCaixa.BackColor = &H80000005
End Sub
Private Sub TxtCaixaPosNeg_GotFocus()
    TxtCaixaPosNeg.SelStart = 0
    TxtCaixaPosNeg.SelLength = Len(TxtCaixaPosNeg)
    TxtCaixaPosNeg.BackColor = &H80000016
End Sub
Private Sub TxtCaixaPosNeg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaPosNeg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("E") Or KeyAscii = Asc("S")) Then KeyAscii = 0: TxtCaixaPosNeg = "": Exit Sub
End Sub
Private Sub TxtCaixaPosNeg_LostFocus()
    TxtCaixaPosNeg.BackColor = &H80000005
End Sub
Private Sub TxtCaixaReceber_DblClick()
    If Trim(TxtCaixaReceber) = "" Then TxtCaixaReceber = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCaixaReceber) = "X" Then TxtCaixaReceber = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaReceber_GotFocus()
    TxtCaixaReceber.SelStart = 0
    TxtCaixaReceber.SelLength = Len(TxtCaixaReceber)
    TxtCaixaReceber.BackColor = &H80000016
End Sub
Private Sub TxtCaixaReceber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaReceber_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaReceber_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaReceber_LostFocus()
    TxtCaixaReceber.BackColor = &H80000005
End Sub
Private Sub TxtCaixaTransfBco_DblClick()
    If Trim(TxtCaixaTransfBco) = "" Then TxtCaixaTransfBco = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCaixaTransfBco) = "X" Then TxtCaixaTransfBco = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaTransfBco_GotFocus()
    TxtCaixaTransfBco.SelStart = 0
    TxtCaixaTransfBco.SelLength = Len(TxtCaixaTransfBco)
    TxtCaixaTransfBco.BackColor = &H80000016
End Sub
Private Sub TxtCaixaTransfBco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfBco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaTransfBco_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaTransfBco_LostFocus()
    TxtCaixaTransfBco.BackColor = &H80000005
End Sub
Private Sub TxtCaixaTransfBcoDef_GotFocus()
    TxtCaixaTransfBcoDef.SelStart = 0
    TxtCaixaTransfBcoDef.SelLength = Len(TxtCaixaTransfBcoDef)
    TxtCaixaTransfBcoDef.BackColor = &H80000016
End Sub
Private Sub TxtCaixaTransfBcoDef_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfBcoDef_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaTransfBcoDef_LostFocus()
    If TxtCaixaTransfBcoDef <> "" Then
        TxtCaixaTransfBcoDef = MFormat(TxtCaixaTransfBcoDef, "###")
        SQL = " SELECT Nome  FROM CadBanco WHERE Codigo = " + MSqlStr(TxtCaixaTransfBcoDef)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Banco Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCaixaTransfBcoDef.SetFocus
            Set TblCons = Nothing
        Else
            MsgBox TblCons("Nome"), vbExclamation, "Atenção !!!"
            Set TblCons = Nothing
        End If
    End If
    TxtCaixaTransfBcoDef.BackColor = &H80000005
End Sub
Private Sub TxtCaixaTransfDif_DblClick()
    If Trim(TxtCaixaTransfDif) = "" Then TxtCaixaTransfDif = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCaixaTransfDif) = "X" Then TxtCaixaTransfDif = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaTransfDif_GotFocus()
    TxtCaixaTransfDif.SelStart = 0
    TxtCaixaTransfDif.SelLength = Len(TxtCaixaTransfDif)
    TxtCaixaTransfDif.BackColor = &H80000016
End Sub
Private Sub TxtCaixaTransfDif_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfDif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaTransfDif_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaTransfDif_LostFocus()
    TxtCaixaTransfDif.BackColor = &H80000005
End Sub
Private Sub TxtCaixaEstorno_DblClick()
    If Trim(TxtCaixaEstorno) = "" Then TxtCaixaEstorno = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCaixaEstorno) = "X" Then TxtCaixaEstorno = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaEstorno_GotFocus()
    TxtCaixaEstorno.SelStart = 0
    TxtCaixaEstorno.SelLength = Len(TxtCaixaEstorno)
    TxtCaixaEstorno.BackColor = &H80000016
End Sub
Private Sub TxtCaixaEstorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaixaEstorno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaEstorno_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaEstorno_LostFocus()
    TxtCaixaEstorno.BackColor = &H80000005
End Sub
Private Sub TxtEstoquesaida_DblClick()
    If Trim(TxtEstoquesaida) = "" Then TxtEstoquesaida = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEstoquesaida) = "X" Then TxtEstoquesaida = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoquesaida_GotFocus()
    TxtEstoquesaida.SelStart = 0
    TxtEstoquesaida.SelLength = Len(TxtEstoquesaida)
    TxtEstoquesaida.BackColor = &H80000016
End Sub
Private Sub TxtEstoquesaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoquesaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoquesaida_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoquesaida_LostFocus()
    TxtEstoquesaida.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueentrada_DblClick()
    If Trim(TxtEstoqueentrada) = "" Then TxtEstoqueentrada = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueentrada) = "X" Then TxtEstoqueentrada = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueentrada_GotFocus()
    TxtEstoqueentrada.SelStart = 0
    TxtEstoqueentrada.SelLength = Len(TxtEstoqueentrada)
    TxtEstoqueentrada.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueentrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueentrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueentrada_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueentrada_LostFocus()
    TxtEstoqueentrada.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueSaidaDv_DblClick()
    If Trim(TxtEstoqueSaidaDv) = "" Then TxtEstoqueSaidaDv = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueSaidaDv) = "X" Then TxtEstoqueSaidaDv = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueSaidaDv_GotFocus()
    TxtEstoqueSaidaDv.SelStart = 0
    TxtEstoqueSaidaDv.SelLength = Len(TxtEstoqueSaidaDv)
    TxtEstoqueSaidaDv.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueSaidaDv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueSaidaDv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueSaidaDv_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueSaidaDv_LostFocus()
    TxtEstoqueSaidaDv.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueEntradaDv_DblClick()
    If Trim(TxtEstoqueEntradaDv) = "" Then TxtEstoqueEntradaDv = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueEntradaDv) = "X" Then TxtEstoqueEntradaDv = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueEntradaDv_GotFocus()
    TxtEstoqueEntradaDv.SelStart = 0
    TxtEstoqueEntradaDv.SelLength = Len(TxtEstoqueEntradaDv)
    TxtEstoqueEntradaDv.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueEntradaDv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueEntradaDv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueEntradaDv_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueEntradaDv_LostFocus()
    TxtEstoqueEntradaDv.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueFat_DblClick()
    If Trim(TxtEstoqueFat) = "" Then TxtEstoqueFat = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueFat) = "X" Then TxtEstoqueFat = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueFat_GotFocus()
    TxtEstoqueFat.SelStart = 0
    TxtEstoqueFat.SelLength = Len(TxtEstoqueFat)
    TxtEstoqueFat.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueFat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueFat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueFat_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueFat_LostFocus()
    TxtEstoqueFat.BackColor = &H80000005
End Sub
Private Sub TxtAjustaPrecoGems_DblClick()
    If Trim(TxtAjustaPrecoGems) = "" Then TxtAjustaPrecoGems = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtAjustaPrecoGems) = "X" Then TxtAjustaPrecoGems = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAjustaPrecoGems_GotFocus()
    TxtAjustaPrecoGems.SelStart = 0
    TxtAjustaPrecoGems.SelLength = Len(TxtAjustaPrecoGems)
    TxtAjustaPrecoGems.BackColor = &H80000016
End Sub
Private Sub TxtAjustaPrecoGems_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAjustaPrecoGems_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtAjustaPrecoGems_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAjustaPrecoGems_LostFocus()
    TxtAjustaPrecoGems.BackColor = &H80000005
End Sub
Private Sub TxtFaturaCusto_DblClick()
    If Trim(TxtFaturaCusto) = "" Then TxtFaturaCusto = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtFaturaCusto) = "X" Then TxtFaturaCusto = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFaturaCusto_GotFocus()
    TxtFaturaCusto.SelStart = 0
    TxtFaturaCusto.SelLength = Len(TxtFaturaCusto)
    TxtFaturaCusto.BackColor = &H80000016
End Sub
Private Sub TxtFaturaCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFaturaCusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFaturaCusto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaturaCusto_LostFocus()
    TxtFaturaCusto.BackColor = &H80000005
End Sub
Private Sub TxtEntradaCm_DblClick()
    If Trim(TxtEntradaCm) = "" Then TxtEntradaCm = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEntradaCm) = "X" Then TxtEntradaCm = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEntradaCm_GotFocus()
    TxtEntradaCm.SelStart = 0
    TxtEntradaCm.SelLength = Len(TxtEntradaCm)
    TxtEntradaCm.BackColor = &H80000016
End Sub
Private Sub TxtEntradaCm_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEntradaCm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEntradaCm_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEntradaCm_LostFocus()
    TxtEntradaCm.BackColor = &H80000005
End Sub
Private Sub TxtOutra_1_GotFocus()
    TxtOutra_1.SelStart = 0
    TxtOutra_1.SelLength = Len(TxtOutra_1)
    TxtOutra_1.BackColor = &H80000016
End Sub
Private Sub TxtOutra_1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtOutra_1 = ""
        FocoPoint = True
        Set Foco = Me.TxtOutra_1
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutra_1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_1_LostFocus()
    MascTip = "99#,###": MascCpo = TxtOutra_1: Mascara: TxtOutra_1 = MascRet
    TxtOutra_1.BackColor = &H80000005
End Sub
Private Sub TxtOutra_2_DblClick()
    If Trim(TxtOutra_2) = "" Then TxtOutra_2 = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtOutra_2) = "X" Then TxtOutra_2 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_2_GotFocus()
    TxtOutra_2.SelStart = 0
    TxtOutra_2.SelLength = Len(TxtOutra_2)
    TxtOutra_2.BackColor = &H80000016
End Sub
Private Sub TxtOutra_2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutra_2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_2_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_2_LostFocus()
    TxtOutra_2.BackColor = &H80000005
End Sub
Private Sub TxtOutra_3_DblClick()
    If Trim(TxtOutra_3) = "" Then TxtOutra_3 = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtOutra_3) = "X" Then TxtOutra_3 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_3_GotFocus()
    TxtOutra_3.SelStart = 0
    TxtOutra_3.SelLength = Len(TxtOutra_3)
    TxtOutra_3.BackColor = &H80000016
End Sub
Private Sub TxtOutra_3_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutra_3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_3_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_3_LostFocus()
    TxtOutra_3.BackColor = &H80000005
    If TxtOutra_3 = "" Then TxtDescDedut = "": TxtDescDedutDupl = ""
End Sub
Private Sub TxtDescDedut_DblClick()
    If Trim(TxtDescDedut) = "" Then TxtDescDedut = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtDescDedut) = "X" Then TxtDescDedut = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDescDedut_GotFocus()
    TxtDescDedut.SelStart = 0
    TxtDescDedut.SelLength = Len(TxtDescDedut)
    TxtDescDedut.BackColor = &H80000016
End Sub
Private Sub TxtDescDedut_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescDedut_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDescDedut_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescDedut_LostFocus()
    TxtDescDedut.BackColor = &H80000005
    If TxtOutra_3 = "" Then TxtDescDedut = "": TxtDescDedutDupl = ""
End Sub
Private Sub TxtDescDedutDupl_DblClick()
    If Trim(TxtDescDedutDupl) = "" Then TxtDescDedutDupl = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtDescDedutDupl) = "X" Then TxtDescDedutDupl = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDescDedutDupl_GotFocus()
    TxtDescDedutDupl.SelStart = 0
    TxtDescDedutDupl.SelLength = Len(TxtDescDedutDupl)
    TxtDescDedutDupl.BackColor = &H80000016
End Sub
Private Sub TxtDescDedutDupl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescDedutDupl_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDescDedutDupl_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescDedutDupl_LostFocus()
    TxtDescDedutDupl.BackColor = &H80000005
    If TxtOutra_3 = "" Then TxtDescDedut = "": TxtDescDedutDupl = ""
End Sub
Private Sub TxtJurDesc_GotFocus()
    TxtJurDesc.SelStart = 0
    TxtJurDesc.SelLength = Len(TxtJurDesc)
    TxtJurDesc.BackColor = &H80000016
End Sub
Private Sub TxtJurDesc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtJurDesc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("J") Or KeyAscii = Asc("D")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtJurDesc_LostFocus()
    TxtJurDesc.BackColor = &H80000005
    If Not (TxtJurDesc = "J" Or TxtJurDesc = "D" Or TxtJurDesc = "") Then
        TxtJurDesc.SetFocus
    End If
End Sub
Private Sub TxtOutra_4_DblClick()
    If Trim(TxtOutra_4) = "" Then TxtOutra_4 = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtOutra_4) = "X" Then TxtOutra_4 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_4_GotFocus()
    TxtOutra_4.SelStart = 0
    TxtOutra_4.SelLength = Len(TxtOutra_4)
    TxtOutra_4.BackColor = &H80000016
End Sub
Private Sub TxtOutra_4_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutra_4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_4_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_4_LostFocus()
    TxtOutra_4.BackColor = &H80000005
End Sub
Private Sub TxtEmbalagemUnitaria_DblClick()
    If Trim(TxtEmbalagemUnitaria) = "" Then TxtEmbalagemUnitaria = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEmbalagemUnitaria) = "X" Then TxtEmbalagemUnitaria = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEmbalagemUnitaria_GotFocus()
    TxtEmbalagemUnitaria.SelStart = 0
    TxtEmbalagemUnitaria.SelLength = Len(TxtEmbalagemUnitaria)
    TxtEmbalagemUnitaria.BackColor = &H80000016
End Sub
Private Sub TxtEmbalagemUnitaria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmbalagemUnitaria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEmbalagemUnitaria_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmbalagemUnitaria_LostFocus()
    TxtEmbalagemUnitaria.BackColor = &H80000005
End Sub
Private Sub TxtBloqCompra_DblClick()
    If Trim(TxtBloqCompra) = "" Then TxtBloqCompra = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtBloqCompra) = "X" Then TxtBloqCompra = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBloqCompra_GotFocus()
    TxtBloqCompra.SelStart = 0
    TxtBloqCompra.SelLength = Len(TxtBloqCompra)
    TxtBloqCompra.BackColor = &H80000016
End Sub
Private Sub TxtBloqCompra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBloqCompra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtBloqCompra_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBloqCompra_LostFocus()
    TxtBloqCompra.BackColor = &H80000005
End Sub
Private Sub TxtBonificacao_DblClick()
    If Trim(TxtBonificacao) = "" Then TxtBonificacao = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtBonificacao) = "X" Then TxtBonificacao = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBonificacao_GotFocus()
    TxtBonificacao.SelStart = 0
    TxtBonificacao.SelLength = Len(TxtBonificacao)
    TxtBonificacao.BackColor = &H80000016
End Sub
Private Sub TxtBonificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBonificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}":: TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii <> Asc("0") Then TxtBonificacao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBonificacao_LostFocus()
    TxtBonificacao.BackColor = &H80000005
End Sub
Private Sub TxtLivrosicms_DblClick()
    If Trim(TxtLivrosIcms) = "" Then TxtLivrosIcms = "X": TxtContabilidade = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLivrosIcms) = "X" Then TxtLivrosIcms = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosicms_GotFocus()
    TxtLivrosIcms.SelStart = 0
    TxtLivrosIcms.SelLength = Len(TxtLivrosIcms)
    TxtLivrosIcms.BackColor = &H80000016
End Sub
Private Sub TxtLivrosicms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivrosicms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosicms_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosicms_LostFocus()
    TxtLivrosIcms.BackColor = &H80000005
End Sub
Private Sub TxtPagar_DblClick()
    If Trim(TxtPagar) = "" Then TxtPagar = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtPagar) = "X" Then TxtPagar = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPagar_GotFocus()
    TxtPagar.SelStart = 0
    TxtPagar.SelLength = Len(TxtPagar)
    TxtPagar.BackColor = &H80000016
End Sub
Private Sub TxtPagar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPagar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPagar_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagar_LostFocus()
    TxtPagar.BackColor = &H80000005
End Sub
Private Sub TxtDevolucao_DblClick()
    If Trim(TxtDevolucao) = "" Then TxtDevolucao = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtDevolucao) = "X" Then TxtDevolucao = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDevolucao_GotFocus()
    TxtDevolucao.SelStart = 0
    TxtDevolucao.SelLength = Len(TxtDevolucao)
    TxtDevolucao.BackColor = &H80000016
End Sub
Private Sub TxtDevolucao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDevolucao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDevolucao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDevolucao_LostFocus()
    TxtDevolucao.BackColor = &H80000005
End Sub
Private Sub TxtFidelidade_DblClick()
    If Trim(TxtFidelidade) = "" Then TxtFidelidade = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtFidelidade) = "X" Then TxtFidelidade = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFidelidade_GotFocus()
    TxtFidelidade.SelStart = 0
    TxtFidelidade.SelLength = Len(TxtFidelidade)
    TxtFidelidade.BackColor = &H80000016
End Sub
Private Sub TxtFidelidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFidelidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFidelidade_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFidelidade_LostFocus()
    TxtFidelidade.BackColor = &H80000005
End Sub
Private Sub TxtDocumentoEspecie_GotFocus()
    TxtDocumentoEspecie.SelStart = 0
    TxtDocumentoEspecie.SelLength = Len(TxtDocumentoEspecie)
    TxtDocumentoEspecie.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoEspecie_LostFocus()
    TxtDocumentoEspecie.BackColor = &H80000005
    TxtDocumentoEspecie = Trim(TxtDocumentoEspecie)
    If TxtDocumentoEspecie <> "" Then
        SQL = " SELECT Codigo FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtDocumentoEspecie)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Documento Especie Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtDocumentoEspecie.SetFocus
            Set TblCons = Nothing
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocumentoEspecieRec_GotFocus()
    TxtDocumentoEspecieRec.SelStart = 0
    TxtDocumentoEspecieRec.SelLength = Len(TxtDocumentoEspecieRec)
    TxtDocumentoEspecieRec.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoEspecieRec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoEspecieRec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoEspecieRec_LostFocus()
    TxtDocumentoEspecieRec.BackColor = &H80000005
    TxtDocumentoEspecieRec = Trim(TxtDocumentoEspecieRec)
    If TxtDocumentoEspecieRec <> "" Then
        SQL = " SELECT Codigo FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtDocumentoEspecieRec)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Documento Especie Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtDocumentoEspecieRec.SetFocus
            Set TblCons = Nothing
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEnergiaEletrica_DblClick()
    If Trim(TxtEnergiaEletrica) = "" Then TxtEnergiaEletrica = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtEnergiaEletrica) = "X" Then TxtEnergiaEletrica = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEnergiaEletrica_GotFocus()
    TxtEnergiaEletrica.SelStart = 0
    TxtEnergiaEletrica.SelLength = Len(TxtEnergiaEletrica)
    TxtEnergiaEletrica.BackColor = &H80000016
End Sub
Private Sub TxtEnergiaEletrica_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEnergiaEletrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEnergiaEletrica_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEnergiaEletrica_LostFocus()
    TxtEnergiaEletrica.BackColor = &H80000005
End Sub
Private Sub TxtTransporte_DblClick()
    If Trim(TxtTransporte) = "" Then TxtTransporte = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtTransporte) = "X" Then TxtTransporte = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTransporte_GotFocus()
    TxtTransporte.SelStart = 0
    TxtTransporte.SelLength = Len(TxtTransporte)
    TxtTransporte.BackColor = &H80000016
End Sub
Private Sub TxtTransporte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTransporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtTransporte_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTransporte_LostFocus()
    TxtTransporte.BackColor = &H80000005
End Sub
Private Sub TxtTelecomunicacao_DblClick()
    If Trim(TxtTelecomunicacao) = "" Then TxtTelecomunicacao = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtTelecomunicacao) = "X" Then TxtTelecomunicacao = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTelecomunicacao_GotFocus()
    TxtTelecomunicacao.SelStart = 0
    TxtTelecomunicacao.SelLength = Len(TxtTelecomunicacao)
    TxtTelecomunicacao.BackColor = &H80000016
End Sub
Private Sub TxtTelecomunicacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTelecomunicacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtTelecomunicacao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTelecomunicacao_LostFocus()
    TxtTelecomunicacao.BackColor = &H80000005
End Sub
Private Sub CarregaReinf4020NatRend()
    '****************************************************************************************************************************
    TxtReinf4020NatRend.AddItem ("10001 Rendimento decorrente do trabalho com vínculo empregatício")
    TxtReinf4020NatRend.AddItem ("10002 Rendimento decorrente do trabalho sem vínculo empregatício")
    TxtReinf4020NatRend.AddItem ("10003 Rendimento decorrente do trabalho pago a trabalhador avulso")
    TxtReinf4020NatRend.AddItem ("10004 Participação nos lucros ou resultados (PLR)")
    TxtReinf4020NatRend.AddItem ("10005 Benefício de Regime Próprio de Previdência Social")
    TxtReinf4020NatRend.AddItem ("10006 Benefício do Regime Geral de Previdência Social")
    TxtReinf4020NatRend.AddItem ("10007 Rendimentos relativos a prestação de serviços de Transporte Rodoviário Internacional de Carga, Auferidos por Transportador Autônomo Pessoa Física, Residente na República do Paraguai, considerado como Sociedade Unipessoal nesse País")
    TxtReinf4020NatRend.AddItem ("10008 Honorários advocatícios de sucumbência recebidos pelos advogados e procuradores públicos de que trata o art. 27 da Lei nº 13.327")
    TxtReinf4020NatRend.AddItem ("10009 Auxílio moradia")
    TxtReinf4020NatRend.AddItem ("10010 Bolsa ao médico residente")
    TxtReinf4020NatRend.AddItem ("11001 Decorrente de Decisão da Justiça do Trabalho")
    TxtReinf4020NatRend.AddItem ("11002 Decorrente de Decisão da Justiça Federal")
    TxtReinf4020NatRend.AddItem ("11003 Decorrente de Decisão da Justiça dos Estados/Distrito Federal")
    TxtReinf4020NatRend.AddItem ("11004 Responsabilidade Civil - juros e indenizações por lucros cessantes, inclusive astreinte")
    TxtReinf4020NatRend.AddItem ("11005 Decisão Judicial – Importâncias pagas a título de indenizações por danos morais, decorrentes de sentença judicial.")
    TxtReinf4020NatRend.AddItem ("12001 Lucro e Dividendo")
    TxtReinf4020NatRend.AddItem ("12002 Resgate de Previdência Complementar - Modalidade Contribuição Definida/Variável - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12003 Resgate de Fundo de Aposentadoria Programada Individual (Fapi)- Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12004 Resgate de Previdência Complementar - Modalidade Benefício Definido - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12005 Resgate de Previdência Complementar - Modalidade Contribuição Definida/Variável - Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12006 Resgate de Fundo de Aposentadoria Programada Individual (Fapi)- Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12007 Resgate de Planos de Seguro de Vida com Cláusula de Cobertura por Sobrevivência- Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12008 Resgate de Planos de Seguro de Vida com Cláusula de Cobertura por Sobrevivência - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12009 Benefício de Previdência Complementar - Modalidade Contribuição Definida/Variável - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12010 Benefício de Fundo de Aposentadoria Programada Individual (Fapi)- Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12011 Benefício de Previdência Complementar - Modalidade Benefício Definido - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12012 Benefício de Previdência Complementar - Modalidade Contribuição Definida/Variável - Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12013 Benefício de Fundo de Aposentadoria Programada Individual (Fapi)- Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12014 Benefício de Planos de Seguro de Vida com Cláusula de Cobertura por Sobrevivência- Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12015 Benefício de Planos de Seguro de Vida com Cláusula de Cobertura por Sobrevivência - Não Optante pela Tributação Exclusiva")
    TxtReinf4020NatRend.AddItem ("12016 Juros sobre o Capital Próprio")
    TxtReinf4020NatRend.AddItem ("12017 Rendimento de Aplicações Financeiras de Renda Fixa,decorrentes de alienação, liquidação (total ou parcial),resgate, cessão ou repactuação do título ou aplicação")
    TxtReinf4020NatRend.AddItem ("12018 Rendimentos auferidos pela entrega de recursos à pessoa jurídica, sob qualquer forma e a qualquer título,independentemente de ser ou não a fonte pagadora instituição autorizada a funcionar pelo Banco Central")
    TxtReinf4020NatRend.AddItem ("12019 Rendimentos predeterminados obtidos em operações conjugadas realizadas: nos mercados de opções de compra e venda em bolsas de valores, de mercadorias e de futuros (box); no mercado a termo nas bolsas de valores, de mercadorias e de futuros, em operações de venda coberta e sem ajustes diários, e no mercado de balcão.")
    TxtReinf4020NatRend.AddItem ("12020 Rendimentos obtidos nas operações de transferência de dívidas realizadas com instituição financeira e outras instituições autorizadas a funcionar pelo Banco Central do Brasil")
    TxtReinf4020NatRend.AddItem ("12021 Rendimentos periódicos produzidos por título ou aplicação, bem como qualquer remuneração adicional aos rendimentos prefixados")
    TxtReinf4020NatRend.AddItem ("12022 Rendimentos auferidos nas operações de mútuo de recursos financeiros entre pessoa física e pessoa jurídica e entre pessoas jurídicas, inclusive controladoras, controladas, coligadas e interligadas")
    TxtReinf4020NatRend.AddItem ("12023 Rendimentos auferidos em operações de adiantamento sobre contratos de câmbio de exportação, não sacado (trava de câmbio), bem como operações com export notes, com debêntures, com depósitos voluntários para garantia de instância e com depósitos judiciais ou administrativos, quando seu levantamento se der em favor do depositante")
    TxtReinf4020NatRend.AddItem ("12024 Rendimentos obtidos nas operações de mútuo e de compra vinculada à revenda tendo por objeto ouro, ativo financeiro")
    TxtReinf4020NatRend.AddItem ("12025 Rendimentos auferidos em contas de depósitos de poupança")
    TxtReinf4020NatRend.AddItem ("12026 Rendimentos auferidos sobre juros produzidos por letras hipotecárias")
    TxtReinf4020NatRend.AddItem ("12027 Rendimentos ou ganhos decorrentes da negociação detítulos ou valores mobiliários de renda fixa em bolsas de valores, de mercadorias, de futuros e assemelhadas")
    TxtReinf4020NatRend.AddItem ("12028 Rendimentos auferidos em outras aplicações financeiras de renda fixa ou de renda variável")
    TxtReinf4020NatRend.AddItem ("12029 Rendimentos auferidos em Fundo de Investimento")
    TxtReinf4020NatRend.AddItem ("12030 Rendimentos auferidos em Fundos de investimento em quotas de fundos de investimento")
    TxtReinf4020NatRend.AddItem ("12031 Rendimentos produzidos por aplicações em fundos de investimento em ações")
    TxtReinf4020NatRend.AddItem ("12032 Rendimentos produzidos por aplicações em fundos de investimento em quotas de fundos de investimento em ações")
    TxtReinf4020NatRend.AddItem ("12033 Rendimentos produzidos por aplicações em Fundos Mútuos de Privatização com recursos do Fundo de Garantia por Tempo de Serviço (FGTS)")
    TxtReinf4020NatRend.AddItem ("12034 Rendimentos auferidos pela carteira dos Fundos de Investimento Imobiliário")
    TxtReinf4020NatRend.AddItem ("12035 Rendimentos distribuídos pelo Fundo de Investimento Imobiliário aos seus cotistas")
    TxtReinf4020NatRend.AddItem ("12036 Rendimento auferido pelo cotista no resgate de cotas na liquidação do Fundo de Investimento Imobiliário")
    TxtReinf4020NatRend.AddItem ("12037 Rendimentos auferidos pela carteira dos Fundos de Investimento Imobiliário – Distribuição semestral")
    TxtReinf4020NatRend.AddItem ("12038 Rendimentos distribuídos pelo Fundo de Investimento Imobiliário aos seus cotistas - – Distribuição semestral")
    TxtReinf4020NatRend.AddItem ("12039 Rendimento auferido pelo cotista no resgate de cotas na liquidação do Fundo de Investimento Imobiliário – Distribuição semestral")
    TxtReinf4020NatRend.AddItem ("12040 Rendimentos e ganhos de capital distribuídos pelo Fundo de Investimento Cultural e Artístico (Ficart)")
    TxtReinf4020NatRend.AddItem ("12041 Rendimentos e ganhos de capital distribuídos pelo Fundo de Financiamento da Indústria Cinematográfica Nacional (Funcines)")
    TxtReinf4020NatRend.AddItem ("12042 Rendimentos auferidos no resgate de quotas de fundos de investimento mantidos com recursos provenientes de conversão de débitos externos brasileiros, e de que participem, exclusivamente, residentes ou domiciliados no exterior")
    TxtReinf4020NatRend.AddItem ("12043 Ganho de capital decorrente da integralização de cotas de fundos ou clubes de investimento por meio da entrega de ativos financeiros")
    TxtReinf4020NatRend.AddItem ("12044 Distribuição de Juros sobre o Capital Próprio pela companhia emissora de ações objeto de empréstimo")
    TxtReinf4020NatRend.AddItem ("12045 Rendimentos de Partes Beneficiárias ou de Fundador")
    TxtReinf4020NatRend.AddItem ("12046 Rendimentos auferidos em operações de swap")
    TxtReinf4020NatRend.AddItem ("12047 Rendimentos auferidos em operações day trade realizadas em bolsa de valores, de mercadorias, de futuros e assemelhadas")
    TxtReinf4020NatRend.AddItem ("12048 Rendimento decorrente de Operação realizada em bolsas de valores, de mercadorias, de futuros, e assemelhadas, exceto day trade")
    TxtReinf4020NatRend.AddItem ("12049 Rendimento decorrente de Operação realizada no mercado de balcão, com intermediação, tendo por objeto ações, ouro ativo financeiro e outros valores mobiliários negociados no mercado à vista")
    TxtReinf4020NatRend.AddItem ("12050 Rendimento decorrente de Operação realizada em mercados de liquidação futura fora de bolsa")
    TxtReinf4020NatRend.AddItem ("12051 Rendimentos de debêntures emitidas por sociedade de propósito específico conforme previsto no art. 2º da Lei nº 12.431 de 2011")
    TxtReinf4020NatRend.AddItem ("12052 Juros sobre o Capital Próprio cujos beneficiários não estejam identificados no momento do registro contábil")
    TxtReinf4020NatRend.AddItem ("12099 Demais rendimentos de Capital")
    TxtReinf4020NatRend.AddItem ("13001 Rendimentos de Aforamento")
    TxtReinf4020NatRend.AddItem ("13002 Rendimentos de Locação ou Sublocação")
    TxtReinf4020NatRend.AddItem ("13003 Rendimentos de Arrendamento ou Subarrendamento")
    TxtReinf4020NatRend.AddItem ("13004 Importâncias pagas por terceiros por conta do locador do bem (juros, comissões etc.)")
    TxtReinf4020NatRend.AddItem ("13005 Importâncias pagas ao locador pelo contrato celebrado (luvas, prêmios etc.)")
    TxtReinf4020NatRend.AddItem ("13006 Benfeitorias e quaisquer melhoramentos realizados no bem locado")
    TxtReinf4020NatRend.AddItem ("13007 Juros decorrente da alienação a prazo de bens")
    TxtReinf4020NatRend.AddItem ("13008 Rendimentos de Direito de Uso ou Passagem de Terrenos e de aproveitamento de águas")
    TxtReinf4020NatRend.AddItem ("13009 Rendimentos de Direito de colher ou extrair recursos vegetais, pesquisar e extrair recursos minerais")
    TxtReinf4020NatRend.AddItem ("13010 Rendimentos de Direito Autoral")
    TxtReinf4020NatRend.AddItem ("13011 Rendimentos de Direito Autoral (quando não percebidos pelo autor ou criador da obra)")
    TxtReinf4020NatRend.AddItem ("13012 Rendimentos de Direito de Imagem")
    TxtReinf4020NatRend.AddItem ("13013 Rendimentos de Direito sobre películas cinematográficas, Obras Audiovisuais, e Videofônicas")
    TxtReinf4020NatRend.AddItem ("13014 Rendimento de Direito relativo a radiodifusão de sons e imagens e serviço de comunicação eletrônica de massa por assinatura")
    TxtReinf4020NatRend.AddItem ("13015 Rendimentos de Direito de Conjuntos Industriais e Invenções")
    TxtReinf4020NatRend.AddItem ("13016 Rendimento de Direito de marcas de indústria e comércio, patentes de invenção e processo ou fórmulas de fabricação")
    TxtReinf4020NatRend.AddItem ("13017 Importâncias pagas por terceiros por conta do cedente dos direitos (juros, comissões etc.) 1;5;7 F O PJ/PF IR")
    TxtReinf4020NatRend.AddItem ("13018 Importâncias pagas ao cedente do direito, pelo contrato celebrado (luvas, prêmios etc.)")
    TxtReinf4020NatRend.AddItem ("13019 Despesas para conservação dos direitos cedidos (quando compensadas pelo uso do bem ou direito)")
    TxtReinf4020NatRend.AddItem ("13020 Juros de mora e quaisquer outras compensações pelo atraso no pagamento de royalties – decorrente de prestação de serviço")
    TxtReinf4020NatRend.AddItem ("13021 Juros de mora e quaisquer outras compensações pelo atraso no pagamento de royalties – decorrente de aquisição de bens")
    TxtReinf4020NatRend.AddItem ("13022 Juros decorrente da alienação a prazo de direitos – decorrente de prestação de serviço")
    TxtReinf4020NatRend.AddItem ("13023 Juros decorrente da alienação a prazo de direitos – decorrente de aquisição de bens")
    TxtReinf4020NatRend.AddItem ("13024 Alienação de bens e direitos do ativo não circulante localizados no Brasil")
    TxtReinf4020NatRend.AddItem ("13025 Rendimento de Direito decorrente da transferência de atleta profissional")
    TxtReinf4020NatRend.AddItem ("13026 Juros e comissões correspondentes à parcela dos créditos de que trata o inciso XI do art. 1º da Lei nº 9.481, de 1997, não aplicada no financiamento de exportações")
    TxtReinf4020NatRend.AddItem ("13098 Demais rendimentos de Royalties")
    TxtReinf4020NatRend.AddItem ("13099 Demais rendimentos de Direito")
    TxtReinf4020NatRend.AddItem ("14001 Prêmios distribuídos, sob a forma de bens e serviços")
    TxtReinf4020NatRend.AddItem ("14002 Prêmios distribuídos, sob a forma de dinheiro,mediante loterias, concursos e sorteios, exceto os de antecipação nos títulos de capitalização e os de amortização e resgate das ações das sociedades anônimas")
    TxtReinf4020NatRend.AddItem ("14003 Prêmios de Proprietários e Criadores de Cavalos de Corrida")
    TxtReinf4020NatRend.AddItem ("14004 Benefícios líquidos mediante sorteio de títulos de capitalização, sem amortização antecipada")
    TxtReinf4020NatRend.AddItem ("14005 Benefícios líquidos resultantes da amortização antecipada, mediante sorteio, dos títulos de capitalização e benefícios atribuídos aos portadores de títulos de capitalização nos lucros da empresa emitente")
    TxtReinf4020NatRend.AddItem ("14006 Prêmios distribuídos, sob a forma de bens e serviços,mediante sorteios de jogos de bingo permanente ou eventual")
    TxtReinf4020NatRend.AddItem ("14007 Prêmios distribuídos, em dinheiro, obtido mediante sorteios de jogos de bingo permanente ou eventual")
    TxtReinf4020NatRend.AddItem ("14008 Importâncias correspondentes a multas e qualquer outra vantagem, ainda que a título de indenização, em virtude de rescisão de contrato")
    TxtReinf4020NatRend.AddItem ("14099 Demais Benefícios Líquidos decorrentes de título de capitalização")
    TxtReinf4020NatRend.AddItem ("15001 Importâncias pagas ou creditadas a cooperativas de trabalho relativas a serviços pessoais que lhes forem prestados por associados destas ou colocados à disposição")
    TxtReinf4020NatRend.AddItem ("15002 Importâncias pagas ou creditadas a associações de profissionais ou assemelhadas, relativas a serviços pessoais que lhes forem prestados por associados destas ou colocados à disposição")
    TxtReinf4020NatRend.AddItem ("15003 Remuneração de Serviços de administração de bens ou negócios em geral, exceto consórcios ou fundos mútuos para aquisição de bens")
    TxtReinf4020NatRend.AddItem ("15004 Remuneração de Serviços de advocacia")
    TxtReinf4020NatRend.AddItem ("15005 Remuneração de Serviços de análise clínica laboratorial")
    TxtReinf4020NatRend.AddItem ("15006 Remuneração de Serviços de análises técnicas")
    TxtReinf4020NatRend.AddItem ("15007 Remuneração de Serviços de arquitetura")
    TxtReinf4020NatRend.AddItem ("15008 Remuneração de Serviços de assessoria e consultoria técnica, exceto serviço de assistência técnica prestado a terceiros e concernente a ramo de indústria ou comércio explorado pelo prestador do serviço")
    TxtReinf4020NatRend.AddItem ("15009 Remuneração de Serviços de assistência social")
    TxtReinf4020NatRend.AddItem ("15010 Remuneração de Serviços de auditoria")
    TxtReinf4020NatRend.AddItem ("15011 Remuneração de Serviços de avaliação e perícia")
    TxtReinf4020NatRend.AddItem ("15012 Remuneração de Serviços de biologia e biomedicina")
    TxtReinf4020NatRend.AddItem ("15013 Remuneração de Serviços de cálculo em geral")
    TxtReinf4020NatRend.AddItem ("15014 Remuneração de Serviços de consultoria")
    TxtReinf4020NatRend.AddItem ("15015 Remuneração de Serviços de contabilidade")
    TxtReinf4020NatRend.AddItem ("15016 Remuneração de Serviços de desenho técnico")
    TxtReinf4020NatRend.AddItem ("15017 Remuneração de Serviços de economia")
    TxtReinf4020NatRend.AddItem ("15018 Remuneração de Serviços de elaboração de projetos")
    TxtReinf4020NatRend.AddItem ("15019 Remuneração de Serviços de engenharia, exceto construção de estradas, pontes, prédios e obras assemelhadas")
    TxtReinf4020NatRend.AddItem ("15020 Remuneração de Serviços de ensino e treinamento")
    TxtReinf4020NatRend.AddItem ("15021 Remuneração de Serviços de estatística")
    TxtReinf4020NatRend.AddItem ("15022 Remuneração de Serviços de fisioterapia")
    TxtReinf4020NatRend.AddItem ("15023 Remuneração de Serviços de fonoaudiologia")
    TxtReinf4020NatRend.AddItem ("15024 Remuneração de Serviços de geologia")
    TxtReinf4020NatRend.AddItem ("15025 Remuneração de Serviços de leilão")
    TxtReinf4020NatRend.AddItem ("15026 Remuneração de Serviços de medicina, exceto aquela prestada por ambulatório, banco de sangue, casa de saúde, casa de recuperação ou repouso sob orientaçãomédica, hospital e pronto-socorro")
    TxtReinf4020NatRend.AddItem ("15027 Remuneração de Serviços de nutricionismo e dietética")
    TxtReinf4020NatRend.AddItem ("15028 Remuneração de Serviços de odontologia")
    TxtReinf4020NatRend.AddItem ("15029 Remuneração de Serviços de organização de feiras de amostras, congressos, seminários, simpósios e congêneres")
    TxtReinf4020NatRend.AddItem ("15030 Remuneração de Serviços de pesquisa em geral")
    TxtReinf4020NatRend.AddItem ("15031 Remuneração de Serviços de planejamento")
    TxtReinf4020NatRend.AddItem ("15032 Remuneração de Serviços de programação")
    TxtReinf4020NatRend.AddItem ("15033 Remuneração de Serviços de prótese")
    TxtReinf4020NatRend.AddItem ("15034 Remuneração de Serviços de psicologia e psicanálise")
    TxtReinf4020NatRend.AddItem ("15035 Remuneração de Serviços de química")
    TxtReinf4020NatRend.AddItem ("15036 Remuneração de Serviços de radiologia e radioterapia")
    TxtReinf4020NatRend.AddItem ("15037 Remuneração de Serviços de relações públicas")
    TxtReinf4020NatRend.AddItem ("15038 Remuneração de Serviços de serviço de despachante")
    TxtReinf4020NatRend.AddItem ("15039 Remuneração de Serviços de terapêutica ocupacional")
    TxtReinf4020NatRend.AddItem ("15040 Remuneração de Serviços de tradução ou interpretação comercial")
    TxtReinf4020NatRend.AddItem ("15041 Remuneração de Serviços de urbanismo")
    TxtReinf4020NatRend.AddItem ("15042 Remuneração de Serviços de veterinária")
    TxtReinf4020NatRend.AddItem ("15043 Remuneração de Serviços de Limpeza")
    TxtReinf4020NatRend.AddItem ("15044 Remuneração de Serviços de Conservação/Manutenção, exceto reformas e obras assemelhadas")
    TxtReinf4020NatRend.AddItem ("15045 Remuneração de Serviços de Segurança/Vigilância/Transporte de valores")
    TxtReinf4020NatRend.AddItem ("15046 Remuneração de Serviços Locação de Mão de obra")
    TxtReinf4020NatRend.AddItem ("15047 Remuneração de Serviços de Assessoria Creditícia")
    TxtReinf4020NatRend.AddItem ("15048 Pagamentos Referentes à Aquisição de Autopeças")
    TxtReinf4020NatRend.AddItem ("15049 Pagamentos a entidades imunes ou isentas – IN RFB")
    TxtReinf4020NatRend.AddItem ("15050 Pagamento a título de transporte internacional de valores efetuado por empresas nacionais estaleiros navais brasileiros nas atividades de conservação,modernização, conversão e reparo de embarcações pré-registradas ou registradas no Registro EspecialBrasileiro (REB)")
    TxtReinf4020NatRend.AddItem ("15051 Pagamento efetuado a empresas estrangeiras de transporte de valores")
    TxtReinf4020NatRend.AddItem ("15052 Demais comissões, corretagens, ou qualquer outra importância paga/creditada pela representação comercial ou pela mediação na realização de negócios civis e comerciais, que não se enquadrem nas situações listadas nos códigos do grupo 20")
    TxtReinf4020NatRend.AddItem ("15099 Demais rendimentos de serviços técnicos, de assistência técnica, de assistência administrativa e semelhantes")
    'TxtReinf4020NatRend.AddItem ("16001 Rendimentos de serviços técnicos, de assistência técnica, de assistência administrativa e semelhantes")
    'TxtReinf4020NatRend.AddItem ("16002 Demais rendimentos de juros e comissões")
    'TxtReinf4020NatRend.AddItem ("16003 Rendimento pago a companhia de navegação aérea e marítima")
    'TxtReinf4020NatRend.AddItem ("16004 Rendimento de Direito relativo a exploração de obras audiovisuais estrangeiras, radiodifusão de sons e imagens e serviço de comunicação eletrônica de massa por assinatura")
    'TxtReinf4020NatRend.AddItem ("16005 Demais Rendimentos de qualquer natureza")
    'TxtReinf4020NatRend.AddItem ("16006 Demais Rendimentos sujeitos à Alíquota Zero")
    TxtReinf4020NatRend.AddItem ("17001 Alimentação")
    TxtReinf4020NatRend.AddItem ("17002 Energia elétrica")
    TxtReinf4020NatRend.AddItem ("17003 Serviços prestados com emprego de materiais")
    TxtReinf4020NatRend.AddItem ("17004 Construção Civil por empreitada com emprego de materiais")
    TxtReinf4020NatRend.AddItem ("17005 Serviços hospitalares de que trata o art. 30 da Instrução Normativa RFB nº 1.234, de 11 de janeiro de 2012")
    TxtReinf4020NatRend.AddItem ("17006 Transporte de cargas, exceto os relacionados na natureza de rendimento")
    TxtReinf4020NatRend.AddItem ("17007 Serviços de auxílio diagnóstico e terapia, patologia clínica, imagenologia, anatomia patológica e citopatológica, medicina nuclear e análises e patologias clínicas, exames por métodos gráficos, procedimentos endoscópicos, radioterapia,quimioterapia, diálise e oxigenoterapia hiperbárica de que trata o art. 31 e parágrafo único da Instrução Normativa RFB nº 1.234, de 2012")
    TxtReinf4020NatRend.AddItem ("17008 Produtos farmacêuticos, de perfumaria, de toucador ou de higiene pessoal adquiridos de produtor, importador,distribuidor ou varejista, exceto os relacionados nas 17009 Mercadorias e bens em geral")
    TxtReinf4020NatRend.AddItem ("17010 Gasolina, inclusive de aviação, óleo diesel, gás liquefeito de petróleo (GLP), combustíveis derivados de petróleo ou de gás natural, querosene de aviação (QAV), e demais produtos derivados de petróleo, adquiridos de refinarias de petróleo, de demais produtores, de importadores, de distribuidor ouvarejista")
    TxtReinf4020NatRend.AddItem ("17011 Álcool etílico hidratado, inclusive para fins carburantes, adquirido diretamente de produtor,importador ou do distribuidor")
    TxtReinf4020NatRend.AddItem ("17012 Biodiesel adquirido de produtor ou importador")
    TxtReinf4020NatRend.AddItem ("17013 Gasolina, exceto gasolina de aviação, óleo diesel e gás liquefeito de petróleo (GLP), derivados de petróleo ou de gás natural e querosene de aviação adquiridos de distribuidores e comerciantes varejistas")
    TxtReinf4020NatRend.AddItem ("17014 Álcool etílico hidratado nacional, inclusive para fins carburantes adquirido de comerciante varejista")
    TxtReinf4020NatRend.AddItem ("17015 Biodiesel adquirido de distribuidores e comerciantes varejistas")
    TxtReinf4020NatRend.AddItem ("17016 Biodiesel adquirido de produtor detentor regular do selo “Combustível Social”, fabricado a partir de mamona ou fruto, caroço ou amêndoa de palma produzidos nas regiões norte e nordeste e no semiárido, por agricultor familiar enquadrado no Programa Nacional de Fortalecimento da Agricultura Familiar (Pronaf)")
    TxtReinf4020NatRend.AddItem ("17017 Transporte internacional de cargas efetuado por empresas nacionais")
    TxtReinf4020NatRend.AddItem ("17018 Estaleiros navais brasileiros nas atividades de Construção, conservação, modernização, conversão e reparo de embarcações pré-registradas ou registradas no REB")
    TxtReinf4020NatRend.AddItem ("17019 Produtos de perfumaria, de toucador e de higiene pessoal a que se refere o § 1º do art. 22 da Instrução Normativa RFB nº 1.234, de 2012, adquiridos de distribuidores e de comerciantes varejistas")
    TxtReinf4020NatRend.AddItem ("17020 Produtos a que se refere o § 2º do art. 22 da Instrução Normativa RFB nº 1.234, de 2012")
    TxtReinf4020NatRend.AddItem ("17021 Produtos de que tratam as alíneas “c” a “k” do inciso I do art. 5º da Instrução Normativa RFB nº 1.234, de 2012")
    TxtReinf4020NatRend.AddItem ("17022 Outros produtos ou serviços beneficiados com isenção,não incidência ou alíquotas zero da Cofins e da Contribuição para o PIS/Pasep, observado o disposto no § 5º do art. 2º da Instrução Normativa RFB nº 1.234, de 2012")
    TxtReinf4020NatRend.AddItem ("17023 Passagens aéreas, rodoviárias e demais serviços de transporte de passageiros, inclusive, tarifa de embarque, exceto transporte internacional de passageiros, efetuado por empresas nacionais")
    TxtReinf4020NatRend.AddItem ("17024 Transporte internacional de passageiros efetuado por empresas nacionais")
    TxtReinf4020NatRend.AddItem ("17025 Serviços prestados por associações profissionais ou assemelhadas e cooperativas")
    TxtReinf4020NatRend.AddItem ("17026 Serviços prestados por bancos comerciais, bancos de investimento, bancos de desenvolvimento, caixas econômicas, sociedades de crédito, financiamento e investimento, sociedades de crédito imobiliário, e câmbio, distribuidoras de títulos e valores mobiliários,")
    TxtReinf4020NatRend.AddItem ("17027 Seguro Saúde")
    TxtReinf4020NatRend.AddItem ("17028 Serviços de abastecimento de água")
    TxtReinf4020NatRend.AddItem ("17029 Telefone")
    TxtReinf4020NatRend.AddItem ("17030 Correio e telégrafos")
    TxtReinf4020NatRend.AddItem ("17031 Vigilância")
    TxtReinf4020NatRend.AddItem ("17032 Limpeza")
    TxtReinf4020NatRend.AddItem ("17033 Locação de mão de obra")
    TxtReinf4020NatRend.AddItem ("17034 Intermediação de negócios")
    TxtReinf4020NatRend.AddItem ("17035 Administração, locação ou cessão de bens imóveis,móveis e direitos de qualquer natureza")
    TxtReinf4020NatRend.AddItem ("17036 Factoring")
    TxtReinf4020NatRend.AddItem ("17037 Plano de saúde humano, veterinário ou odontológico com valores fixos por servidor, por empregado ou por animal")
    TxtReinf4020NatRend.AddItem ("17038 Pagamento efetuado a sociedade cooperativa pelo fornecimento de bens, conforme art. 24, da IN 1234/12.")
    TxtReinf4020NatRend.AddItem ("17039 Pagamento a Cooperativa de produção, em relação aos atos decorrentes da comercialização ou da industrialização de produtos de seus associados,excetuado o previsto no §§ 1º e 2º do art. 25 da IN 1.234/12")
    TxtReinf4020NatRend.AddItem ("17040 Serviços prestados por associações profissionais ou assemelhadas e cooperativas que envolver parcela de serviços fornecidos por terceiros não cooperados ou não associados, contratados ou conveniados, para cumprimento de contratos – Serviços prestados com emprego de materiais, inclusive o de que trata a alínea “C” do Inciso II do art. 27 da IN 1.1234.")
    TxtReinf4020NatRend.AddItem ("17041 Serviços prestados por associações profissionais ou assemelhadas e cooperativas que envolver parcela de serviços fornecidos por terceiros não cooperados ou não associados, contratados ou conveniados, para cumprimento de contratos - Demais serviços")
    TxtReinf4020NatRend.AddItem ("17042 Pagamentos efetuados às associações e às cooperativas de médicos e de odontólogos, relativamente às importâncias recebidas a título de comissão, taxa de administração ou de adesão ao plano")
    TxtReinf4020NatRend.AddItem ("17043 Pagamento efetuado a sociedade cooperativa de produção, em relação aos atos decorrentes da comercialização ou de industrialização, pelas cooperativas agropecuárias e de pesca, de produtos adquiridos de não associados, agricultores, pecuaristas ou pescadores, para completar lotes destinados aoa cumprimento de contratos ou para suprir capacidade ociosa de suas instalações industriais, conforme § 1º do art. 25, da IN 1234/12.")
    TxtReinf4020NatRend.AddItem ("17044 Pagamento referente a aluguel de imóvel quando efetuado à entidade aberta de previdência complementar sem fins lucrativos, de que trata o art 34, § 2º da IN 1.234/2012.")
    TxtReinf4020NatRend.AddItem ("17045 Serviços prestados por cooperativas de radiotaxi, bem como àquelas cujos cooperados se dediquem a serviços relacionados a atividades culturais e demais")
    TxtReinf4020NatRend.AddItem ("17046 Pagamento efetuado na aquisição de bem imóvel, quando o vendedor for pessoa jurídica que exerce a atividade de compra e venda de imóveis, ou quando se tratar de imóveis adquiridos de entidades abertas de previdência complementar com fins lucrativos, conforme art. 23, inc I, da IN RFB 1234/2012.")
    TxtReinf4020NatRend.AddItem ("17047 Pagamento efetuado na aquisição de bem imóvel adquirido pertencente ao ativo não circulante da empresa vendedora, conforme art. 23, inc II da IN RFB 1234/2012.")
    TxtReinf4020NatRend.AddItem ("17048 Pagamento efetuado na aquisição de bem imóvel adquirido de entidade aberta de previdência complementar sem fins lucrativos, conforme art. 23,inc III, da IN RFB 1234/2012.")
    TxtReinf4020NatRend.AddItem ("17049 Propaganda e Publicidade, em desconformidade ao art 16 da IN RFB 1234/2012, referente ao § 4º do citado artigo.")
    TxtReinf4020NatRend.AddItem ("17050 Propaganda e Publicidade, em conformidade ao art 16 da IN RFB 1234/2012, referente ao § 4º do citado artigo.")
    TxtReinf4020NatRend.AddItem ("17099 Demais serviços")
    TxtReinf4020NatRend.AddItem ("18001 Fornecimento de bens, nos termos do art. 33 da Lei nº 10.833, de 2003")
    TxtReinf4020NatRend.AddItem ("18002 Prestação de serviços em geral, nos termos do art. 33 da Lei nº 10.833, de 2003")
    TxtReinf4020NatRend.AddItem ("18003 Transporte internacional de cargas ou de passageiros efetuados por empresas nacionais, aos estaleiros navais brasileiros e na aquisição de produtos isentos ou com Alíquota zero da Cofins e Pis/Pasep, conforme art. 4º, da IN SRF nº 475 de 2004.")
    TxtReinf4020NatRend.AddItem ("18004 Pagamentos efetuados às cooperativas, em relação aos atos cooperativos, conforme art. 5º, da IN SRF nº 475 de 2004.")
    TxtReinf4020NatRend.AddItem ("18005 Aquisição de imóvel pertencente a ativo permanente da empresa vendedora, conforme art. 19, II, da IN SRF nº 475 de 2004.")
    TxtReinf4020NatRend.AddItem ("18006 Pagamentos efetuados às sociedades cooperativas,pelo fornecimento de bens ou serviços, conforme art.24, II, da IN SRF nº 475 de 2004.")
    TxtReinf4020NatRend.AddItem ("18007 Pagamentos efetuados à sociedade cooperativa de produção, em relação aos atos decorrentes da comercialização ou industrialização de produtos de seus associados, conforme art. 25, da IN SRF nº 475de 2004.")
    TxtReinf4020NatRend.AddItem ("18008 Pagamentos efetuados às cooperativas de trabalho, pela prestação de serviços pessoais prestados pelos cooperados, nos termos do art. 26, da IN SRF nº 475 de 2004.")
    'TxtReinf4020NatRend.AddItem ("19001 Pagamento de remuneração indireta a Beneficiário não identificado")
    'TxtReinf4020NatRend.AddItem ("19009 Pagamento a Beneficiário não identificado")
    TxtReinf4020NatRend.AddItem ("20001 Rendimento de Serviços de propaganda e publicidade")
    TxtReinf4020NatRend.AddItem ("20002 Importâncias a título de comissões e corretagens relativas a colocação ou negociação de títulos de renda fixa")
    TxtReinf4020NatRend.AddItem ("20003 Importâncias a título de comissões e corretagens relativas a operações realizadas em Bolsas de Valores e em Bolsas de Mercadorias")
    TxtReinf4020NatRend.AddItem ("20004 Importâncias a título de comissões e corretagens relativas a distribuição de emissão de valores mobiliários, quando a pessoa jurídica atuar como agente da companhia emissora")
    TxtReinf4020NatRend.AddItem ("20005 Importâncias a título de comissões e corretagens relativas a operações de câmbio")
    TxtReinf4020NatRend.AddItem ("20006 Importâncias a título de comissões e corretagens relativas a vendas de passagens, excursões ou viagens")
    TxtReinf4020NatRend.AddItem ("20007 Importâncias a título de comissões e corretagens relativas a administração de cartões de crédito")
    TxtReinf4020NatRend.AddItem ("20008 Importâncias a título de comissões e corretagens relativas a prestação de serviços de distribuição de refeições pelo sistema de refeições-convênio")
    TxtReinf4020NatRend.AddItem ("20009 Importâncias a título de comissões e corretagens relativas a prestação de serviço de administração de convenios")
    '****************************************************************************************************************************
End Sub
Private Sub TxtReinf4020NatRend_DropDown()
    Dim MaxLen As Double
    Dim MaxItem As Integer
     '****************************************************************************************************************************
    TxtReinf4020NatRend.BackColor = &H80000005
    TxtReinf4020NatRend = ""
    TxtReinf4020NatRend.ToolTipText = ""
     '****************************************************************************************************************************
    Titulo = LblReinf4020NatRend.Caption
     '****************************************************************************************************************************
    MaxLen = 0
     '****************************************************************************************************************************
    For A = 0 To TxtReinf4020NatRend.ListCount - 1
        If Len(TxtReinf4020NatRend.List(A)) > MaxLen Then MaxLen = Len(TxtReinf4020NatRend.List(A)): MaxItem = A
    Next
    '****************************************************************************************************************************
    LblReinf4020NatRend.Caption = TxtReinf4020NatRend.List(MaxItem)
    TxtReinf4020NatRend.Width = LblReinf4020NatRend.Width + 400
    LblReinf4020NatRend.Caption = Titulo
    TxtReinf4020NatRend.Left = 150
    '****************************************************************************************************************************
End Sub
Private Sub TxtReinf4020NatRend_Click()
    If TxtReinf4020NatRend.Width = 1515 Then
        TxtReinf4020NatRend = Trim(Left(TxtReinf4020NatRend, 5))
        DescricaoReinf4020NatRend
    End If
End Sub
Private Sub FraSpedReinf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If TxtReinf4020NatRend.Width <> 1515 Then
         TxtReinf4020NatRend.Width = 1515
         TxtReinf4020NatRend.Left = 2200
         TxtReinf4020NatRend = Trim(Left(TxtReinf4020NatRend, 5))
         DescricaoReinf4020NatRend
         DoEvents
    End If
End Sub
Private Sub TxtReinf4020NatRend_Change()
    If TxtReinf4020NatRend <> "" Then
        TxtReinf4020NatRend.SelStart = 0
        TxtReinf4020NatRend.SelLength = Len(TxtReinf4020NatRend)
        TxtReinf4020NatRend.BackColor = &H80000016
    End If
End Sub
Private Sub TxtReinf4020NatRend_GotFocus()
    TxtReinf4020NatRend.SelStart = 0
    TxtReinf4020NatRend.SelLength = Len(TxtReinf4020NatRend)
    TxtReinf4020NatRend.BackColor = &H80000016
End Sub
Private Sub TxtReinf4020NatRend_KeyDown(KeyCode As Integer, Shift As Integer)
    If TxtReinf4020NatRend.Width = 1515 Then
        If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
        If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    End If
End Sub
Private Sub TxtReinf4020NatRend_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtReinf4020NatRend_LostFocus()
    TxtReinf4020NatRend.BackColor = &H80000005
    TxtReinf4020NatRend.Width = 1515
    TxtReinf4020NatRend.Left = 2200
    MascTip = "#####": MascCpo = TxtReinf4020NatRend: Mascara: TxtReinf4020NatRend = MascRet
    DescricaoReinf4020NatRend
End Sub
Private Sub DescricaoReinf4020NatRend()
    TxtReinf4020NatRend.ToolTipText = "NÃO CADASTRADO-CÓDIGO INVÁLIDO"
    For A = 0 To TxtReinf4020NatRend.ListCount - 1
        If Left(TxtReinf4020NatRend.List(A), 5) = TxtReinf4020NatRend Then
           TxtReinf4020NatRend.ToolTipText = TxtReinf4020NatRend.List(A)
           Exit For
        End If
    Next
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Exportar()
    Exit Sub
    SQL = " SELECT Count(CadTipoMovimento.Codigo) AS  Linhas FROM CadTipoMovimento WHERE CadTipoMovimento.UltimaAlteracao IS NOT  NULL "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Regs = TblCons("Linhas")
    Set TblCons = Nothing
    If Regs <> 0 Then
        If Regs = 1 Then
            Ms$ = Ms$ + "EXISTE " + CStr(Regs) + " REGISTRO ALTERADO NESTE SISTEMA" + Chr(13)
        Else
            Ms$ = Ms$ + "EXISTEM " + CStr(Regs) + " REGISTROS ALTERADOS NESTE SISTEMA" + Chr(13)
        End If
        Ms$ = Ms$ + "DESEJA VALIDAR O SISTEMA INTEGRADO ???"
        Msg = MsgBox(Ms$, vbExclamation + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = " SELECT * FROM CadTipoMovimento WHERE CadTipoMovimento.UltimaAlteracao IS NOT  NULL "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\CadTip.Txt"
            Open Arq For Append As #1
            TblCons.MoveFirst
100
            Print #1, "Codigo"; Tab(20); TblCons("Codigo")
            Print #1, "Nome"; Tab(20); TblCons("Nome")
            Print #1, "Contabilidade"; Tab(20); TblCons("Contabilidade")
            Print #1, "Debite"; Tab(20); Left(TblCons("Debite"), 6) + Mid(TblCons("Debite"), 8, 4)
            Print #1, "Credite"; Tab(20); Left(TblCons("Credite"), 6) + Mid(TblCons("Credite"), 8, 4)
            Print #1, "Cf"; Tab(20); TblCons("Cf")
            Print #1, "CC"; Tab(20); TblCons("CC")
            Print #1, "Cfop"; Tab(20); TblCons("Cfop")
            Print #1, "Icms"; Tab(20); TblCons("Icms")
            Print #1, "Pis"; Tab(20); TblCons("Pis")
            Print #1, "Cofins"; Tab(20); TblCons("Cofins")
            Print #1, "Ipi"; Tab(20); TblCons("Ipi")
            Print #1, "Irrf"; Tab(20); TblCons("Irrf")
            Print #1, "Iss"; Tab(20); TblCons("Iss")
            Print #1, "Livrosipi"; Tab(20); TblCons("Livrosipi")
            Print #1, "Livrosdip"; Tab(20); TblCons("Livrosdip")
            Print #1, "Livrosps"; Tab(20); TblCons("Livrosps")
            Print #1, "Livrosm3"; Tab(20); TblCons("Livrosm3")
            Print #1, "Custo"; Tab(20); TblCons("Custo")
            Print #1, "Vista"; Tab(20); TblCons("Vista")
            Print #1, "Prazo"; Tab(20); TblCons("Prazo")
            Print #1, "Comissao"; Tab(20); TblCons("Comissao")
            Print #1, "Receber"; Tab(20); TblCons("Receber")
            Print #1, "Financeiro"; Tab(20); TblCons("Financeiro")
            Print #1, "Estoquesaida"; Tab(20); TblCons("Estoquesaida")
            Print #1, "Estoqueentrada"; Tab(20); TblCons("Estoqueentrada")
            Print #1, "EstoqueSaidaDv"; Tab(20); TblCons("EstoqueSaidaDv")
            Print #1, "EstoqueEntradaDv"; Tab(20); TblCons("EstoqueEntradaDv")
            Print #1, "Outra_1"; Tab(20); TblCons("Outra_1")
            Print #1, "Outra_2"; Tab(20); TblCons("Outra_2")
            Print #1, "Outra_3"; Tab(20); TblCons("Outra_3")
            Print #1, "Outra_4"; Tab(20); TblCons("Outra_4")
            Print #1, "EmbalagemUnitaria"; Tab(20); TblCons("EmbalagemUnitaria")
            Print #1, "LivrosIcms"; Tab(20); TblCons("LivrosIcms")
            Print #1, "Pagar"; Tab(20); TblCons("Pagar")
            Print #1, "FiscalVista"; Tab(20); TblCons("FiscalVista")
            Print #1, String(80, "-")
            If TblCons.EOF Then GoTo 200
            TblCons.MoveNext
            If TblCons.EOF Then GoTo 200
            GoTo 100
200
            Set TblCons = Nothing
            Close 1
            '********************************************************************************************************************
            SQL = "UPDATE CadTipoMovimento SET "
            SQL = SQL + " UltimaAlteracao = NULL"
            AbreTabela.SqlSELECT (SQL)
            Screen.MousePointer = 0
        End If
    End If
End Sub
