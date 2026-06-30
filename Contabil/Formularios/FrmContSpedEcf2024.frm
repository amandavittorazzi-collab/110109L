VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContSpedEcf2024 
   Caption         =   "Gerador do Sped ECF (Escrituração Contábil Fiscal)"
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
   Icon            =   "FrmContSpedEcf2024.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   60
      TabIndex        =   21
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
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   3945
         Left            =   3990
         TabIndex        =   28
         ToolTipText     =   "Valor da Doação no Período"
         Top             =   1200
         Width           =   7395
         _ExtentX        =   13044
         _ExtentY        =   6959
         _Version        =   393216
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "Contabilista"
         TabPicture(0)   =   "FrmContSpedEcf2024.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Parametros"
         TabPicture(1)   =   "FrmContSpedEcf2024.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "TxtResultado"
         Tab(1).Control(1)=   "TxtCsll"
         Tab(1).Control(2)=   "TxtIrpj"
         Tab(1).Control(3)=   "ChkCaixa"
         Tab(1).Control(4)=   "TxtAliq_Csll"
         Tab(1).Control(5)=   "TxtVlrLucro"
         Tab(1).Control(6)=   "TxtNoie"
         Tab(1).Control(7)=   "TxtCnae_Fiscal"
         Tab(1).Control(8)=   "TxtCod_Nat"
         Tab(1).Control(9)=   "ChkE_Com_Ti"
         Tab(1).Control(10)=   "ChkPgto_Ext"
         Tab(1).Control(11)=   "ChkArea_Com"
         Tab(1).Control(12)=   "ChkZon_Exp"
         Tab(1).Control(13)=   "ChkPolo_Am"
         Tab(1).Control(14)=   "ChkPj_Hab"
         Tab(1).Control(15)=   "ChkCap_Inf"
         Tab(1).Control(16)=   "ChkInov_Tec"
         Tab(1).Control(17)=   "ChkRend_Serv"
         Tab(1).Control(18)=   "ChkRoy_Pag"
         Tab(1).Control(19)=   "ChkRoy_Rec"
         Tab(1).Control(20)=   "ChkCom_Exp"
         Tab(1).Control(21)=   "ChkAtiv_Ext"
         Tab(1).Control(22)=   "ChkRec_Ext"
         Tab(1).Control(23)=   "ChkVend_Exp"
         Tab(1).Control(24)=   "Check28"
         Tab(1).Control(25)=   "ChkPgto_Rem"
         Tab(1).Control(26)=   "ChkPart_Colig"
         Tab(1).Control(27)=   "ChkDoa_Eleit"
         Tab(1).Control(28)=   "ChkFin"
         Tab(1).Control(29)=   "ChkRed_Isen"
         Tab(1).Control(30)=   "ChkLuc_Exp"
         Tab(1).Control(31)=   "ChkAtiv_Rural"
         Tab(1).Control(32)=   "ChkPart_Ext"
         Tab(1).Control(33)=   "ChkPj_Enquad"
         Tab(1).Control(34)=   "ChkOp_Vinc"
         Tab(1).Control(35)=   "ChkOp_Ext"
         Tab(1).Control(36)=   "ChkPart_Cons"
         Tab(1).Control(37)=   "ChkAdm_Fun_Clu"
         Tab(1).Control(38)=   "TxtQte_Scp"
         Tab(1).Control(39)=   "ChkOptantePaes"
         Tab(1).Control(40)=   "ChkOptanteRefis"
         Tab(1).Control(41)=   "LblResultado"
         Tab(1).Control(42)=   "LblCsll"
         Tab(1).Control(43)=   "LblIrpj"
         Tab(1).Control(44)=   "LblAliq_Csll"
         Tab(1).Control(45)=   "Label14"
         Tab(1).Control(46)=   "Label13"
         Tab(1).Control(47)=   "Label12"
         Tab(1).Control(48)=   "Label11"
         Tab(1).Control(49)=   "Label10"
         Tab(1).ControlCount=   50
         TabCaption(2)   =   "Sócios-SCP"
         TabPicture(2)   =   "FrmContSpedEcf2024.frx":0902
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraSocios"
         Tab(2).Control(1)=   "CmdY600"
         Tab(2).ControlCount=   2
         TabCaption(3)   =   "Fat.Cnae-Y540"
         TabPicture(3)   =   "FrmContSpedEcf2024.frx":091E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraCnae"
         Tab(3).Control(1)=   "LblTotal540"
         Tab(3).ControlCount=   2
         TabCaption(4)   =   "Part.Politico-Y580"
         TabPicture(4)   =   "FrmContSpedEcf2024.frx":093A
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Frame5"
         Tab(4).Control(1)=   "LblTotal580"
         Tab(4).ControlCount=   2
         Begin VB.TextBox TxtResultado 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -69555
            MaxLength       =   13
            TabIndex        =   107
            ToolTipText     =   "Use a conta do Grupo 2-Passivo"
            Top             =   1710
            Width           =   1700
         End
         Begin VB.TextBox TxtCsll 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -69555
            MaxLength       =   13
            TabIndex        =   109
            Top             =   2040
            Width           =   1700
         End
         Begin VB.TextBox TxtIrpj 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -69555
            MaxLength       =   13
            TabIndex        =   111
            Top             =   2370
            Width           =   1700
         End
         Begin VB.CommandButton CmdY600 
            Caption         =   "&Cadastro de Sócios para o Y600"
            Height          =   1035
            Left            =   -74880
            Picture         =   "FrmContSpedEcf2024.frx":0956
            Style           =   1  'Graphical
            TabIndex        =   135
            Top             =   2670
            Width           =   7095
         End
         Begin VB.CheckBox ChkCaixa 
            Alignment       =   1  'Right Justify
            Caption         =   "Regime de Caixa"
            Height          =   225
            Left            =   -74900
            TabIndex        =   65
            Top             =   750
            Width           =   1695
         End
         Begin VB.TextBox TxtAliq_Csll 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -73455
            MaxLength       =   1
            TabIndex        =   67
            ToolTipText     =   "PJ Sujeita à Alíquota da CSLL de  (1)-9%  (2)-17%   (3)-20%"
            Top             =   970
            Width           =   270
         End
         Begin VB.Frame Frame5 
            Caption         =   "Partido Politico"
            Height          =   1395
            Left            =   -74880
            TabIndex        =   125
            Top             =   360
            Width           =   7155
            Begin VB.TextBox TxtPoliticoFormaDoacao 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2730
               MaxLength       =   14
               TabIndex        =   129
               ToolTipText     =   $"FrmContSpedEcf2024.frx":1220
               Top             =   990
               Width           =   555
            End
            Begin VB.TextBox TxtPoliticoBeneficiario 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2130
               MaxLength       =   14
               TabIndex        =   128
               ToolTipText     =   "Tipo de Beneficiário da Doação:01-Candidato a cargo eletivo   02-Comitê financeiro   03-Partido político"
               Top             =   990
               Width           =   555
            End
            Begin VB.CommandButton CmdPoliticoAdd 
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
               TabIndex        =   131
               Top             =   990
               Width           =   285
            End
            Begin VB.TextBox TxtPoliticoValor 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   5010
               TabIndex        =   130
               ToolTipText     =   "Faturamento Anual do Cnae"
               Top             =   990
               Width           =   1680
            End
            Begin VB.TextBox TxtPoliticoCnpj 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   90
               MaxLength       =   14
               TabIndex        =   127
               ToolTipText     =   "Cnpj do Partido Politico"
               Top             =   990
               Width           =   2000
            End
            Begin VB.ListBox ListaPolitico 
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
               TabIndex        =   126
               ToolTipText     =   "Duplo Click [Excluir]"
               Top             =   210
               Width           =   6945
            End
         End
         Begin VB.Frame FraCnae 
            Caption         =   "Cnae"
            Height          =   1395
            Left            =   -74880
            TabIndex        =   118
            Top             =   360
            Width           =   7155
            Begin VB.ListBox ListaCnae 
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
               TabIndex        =   119
               ToolTipText     =   "Duplo Click [Excluir]"
               Top             =   210
               Width           =   6945
            End
            Begin VB.TextBox TxtCnae 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   90
               MaxLength       =   7
               TabIndex        =   120
               ToolTipText     =   "CNAE"
               Top             =   990
               Width           =   2000
            End
            Begin VB.TextBox TxtCnaeFat 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   5010
               TabIndex        =   123
               ToolTipText     =   "Faturamento do Cnae no Período"
               Top             =   990
               Width           =   1680
            End
            Begin VB.CommandButton CmdCnaeAdd 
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
               TabIndex        =   124
               Top             =   990
               Width           =   285
            End
            Begin Threed.SSCommand CmdCalcY540 
               Height          =   315
               Left            =   4500
               TabIndex        =   122
               ToolTipText     =   "Calcular"
               Top             =   990
               Width           =   315
               _Version        =   65536
               _ExtentX        =   556
               _ExtentY        =   556
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmContSpedEcf2024.frx":12BD
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "CALCULAR  >>>>>>"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   2580
               TabIndex        =   121
               Top             =   1020
               Width           =   1740
            End
         End
         Begin VB.TextBox TxtVlrLucro 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -72165
            TabIndex        =   99
            ToolTipText     =   "Base de cálculo do IRPJ sobre o lucro real após as compensações de prejuízos - Utilizado no N500"
            Top             =   3540
            Visible         =   0   'False
            Width           =   1500
         End
         Begin VB.Frame FraSocios 
            Caption         =   "Sócios apenas para SCP"
            Height          =   1395
            Left            =   -74880
            TabIndex        =   113
            Top             =   360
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
               TabIndex        =   117
               Top             =   990
               Width           =   285
            End
            Begin VB.TextBox TxtSocioCpf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5010
               MaxLength       =   11
               TabIndex        =   116
               ToolTipText     =   "Cpf do Sócio"
               Top             =   990
               Width           =   1680
            End
            Begin VB.TextBox TxtSocio 
               Height          =   315
               Left            =   90
               MaxLength       =   50
               TabIndex        =   115
               ToolTipText     =   "Nome do Sócio"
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
               TabIndex        =   114
               ToolTipText     =   "Duplo Click [Excluir]"
               Top             =   210
               Width           =   6945
            End
         End
         Begin VB.TextBox TxtNoie 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -70305
            MaxLength       =   7
            TabIndex        =   105
            ToolTipText     =   "Número de Ordem do Instrumento de Escrituração constante na escrituração da ECD"
            Top             =   990
            Width           =   900
         End
         Begin VB.TextBox TxtCnae_Fiscal 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -70305
            MaxLength       =   7
            TabIndex        =   103
            ToolTipText     =   "Código da Atividade Econômica (CNAE-Fiscal)"
            Top             =   690
            Width           =   900
         End
         Begin VB.TextBox TxtCod_Nat 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -70005
            MaxLength       =   4
            TabIndex        =   101
            ToolTipText     =   "Código de natureza jurídica"
            Top             =   420
            Width           =   600
         End
         Begin VB.CheckBox ChkE_Com_Ti 
            Alignment       =   1  'Right Justify
            Caption         =   "E-Com_Ti"
            Height          =   225
            Left            =   -73000
            TabIndex        =   87
            ToolTipText     =   "Comércio Eletrônico e Tecnologia da Informação"
            Top             =   1335
            Width           =   1695
         End
         Begin VB.CheckBox ChkPgto_Ext 
            Alignment       =   1  'Right Justify
            Caption         =   "Pgto_Ext"
            Height          =   225
            Left            =   -73000
            TabIndex        =   86
            ToolTipText     =   "Pagamentos ao Exterior ou a Não Residentes"
            Top             =   1140
            Width           =   1695
         End
         Begin VB.CheckBox ChkArea_Com 
            Alignment       =   1  'Right Justify
            Caption         =   "Area_Com"
            Height          =   225
            Left            =   -73000
            TabIndex        =   97
            ToolTipText     =   "Áreas de Livre Comércio"
            Top             =   3240
            Width           =   1695
         End
         Begin VB.CheckBox ChkZon_Exp 
            Alignment       =   1  'Right Justify
            Caption         =   "Zon_Exp"
            Height          =   225
            Left            =   -73000
            TabIndex        =   96
            ToolTipText     =   "Zonas de Processamento de Exportação"
            Top             =   3060
            Width           =   1695
         End
         Begin VB.CheckBox ChkPolo_Am 
            Alignment       =   1  'Right Justify
            Caption         =   "Polo_Am"
            Height          =   225
            Left            =   -73000
            TabIndex        =   95
            ToolTipText     =   "Pólo Industrial de Manaus e Amazônia Ocidental"
            Top             =   2865
            Width           =   1695
         End
         Begin VB.CheckBox ChkPj_Hab 
            Alignment       =   1  'Right Justify
            Caption         =   "Pj_Hab"
            Height          =   225
            Left            =   -73000
            TabIndex        =   94
            ToolTipText     =   $"FrmContSpedEcf2024.frx":1857
            Top             =   2685
            Width           =   1695
         End
         Begin VB.CheckBox ChkCap_Inf 
            Alignment       =   1  'Right Justify
            Caption         =   "Cap_Inf"
            Height          =   225
            Left            =   -73000
            TabIndex        =   93
            ToolTipText     =   "Capacitação de Informática e Inclusão Digital"
            Top             =   2490
            Width           =   1695
         End
         Begin VB.CheckBox ChkInov_Tec 
            Alignment       =   1  'Right Justify
            Caption         =   "Inov_Tec"
            Height          =   225
            Left            =   -73000
            TabIndex        =   92
            ToolTipText     =   "Inovação Tecnológica e Desenvolvimento Tecnológico"
            Top             =   2295
            Width           =   1695
         End
         Begin VB.CheckBox ChkRend_Serv 
            Alignment       =   1  'Right Justify
            Caption         =   "Rend_Serv"
            Height          =   225
            Left            =   -73000
            TabIndex        =   90
            ToolTipText     =   "Rendimentos Relativos a Serviços, Juros e Dividendos Recebidos do Brasil e do Exterior"
            Top             =   1920
            Width           =   1695
         End
         Begin VB.CheckBox ChkRoy_Pag 
            Alignment       =   1  'Right Justify
            Caption         =   "Roy_Pag"
            Height          =   225
            Left            =   -73000
            TabIndex        =   89
            ToolTipText     =   "Royalties Pagos a Beneficiários do Brasil e do Exterior"
            Top             =   1725
            Width           =   1695
         End
         Begin VB.CheckBox ChkRoy_Rec 
            Alignment       =   1  'Right Justify
            Caption         =   "Roy_Rec"
            Height          =   225
            Left            =   -73000
            TabIndex        =   88
            ToolTipText     =   "Royalties Recebidos do Brasil e do Exterior"
            Top             =   1545
            Width           =   1695
         End
         Begin VB.CheckBox ChkCom_Exp 
            Alignment       =   1  'Right Justify
            Caption         =   "Com_Exp"
            Height          =   225
            Left            =   -73000
            TabIndex        =   85
            ToolTipText     =   "PJ Comercial Exportadora"
            Top             =   970
            Width           =   1695
         End
         Begin VB.CheckBox ChkAtiv_Ext 
            Alignment       =   1  'Right Justify
            Caption         =   "Ativ_Ext"
            Height          =   225
            Left            =   -73000
            TabIndex        =   84
            ToolTipText     =   "Ativos no Exterior"
            Top             =   780
            Width           =   1695
         End
         Begin VB.CheckBox ChkRec_Ext 
            Alignment       =   1  'Right Justify
            Caption         =   "Rec_Ext"
            Height          =   225
            Left            =   -73000
            TabIndex        =   83
            ToolTipText     =   "Recebimentos do Exterior ou de Não Residentes"
            Top             =   590
            Width           =   1695
         End
         Begin VB.CheckBox ChkVend_Exp 
            Alignment       =   1  'Right Justify
            Caption         =   "Vend_Exp"
            Height          =   225
            Left            =   -73000
            TabIndex        =   82
            ToolTipText     =   "PJ Efetuou Vendas a Empresa Comercial Exportadora com Fim Específico de Exportação"
            Top             =   400
            Width           =   1695
         End
         Begin VB.CheckBox Check28 
            Alignment       =   1  'Right Justify
            Caption         =   "E-Com_Ti"
            Height          =   225
            Left            =   -73000
            TabIndex        =   112
            ToolTipText     =   "Comércio Eletrônico e Tecnologia da Informação"
            Top             =   3060
            Width           =   1695
         End
         Begin VB.CheckBox ChkPgto_Rem 
            Alignment       =   1  'Right Justify
            Caption         =   "Pgto_Rem"
            Height          =   225
            Left            =   -73000
            TabIndex        =   91
            ToolTipText     =   "Pagamentos ou Remessas a Título de Serviços, Juros e Dividendos a Beneficiários do Brasil e do Exterior"
            Top             =   2115
            Width           =   1695
         End
         Begin VB.CheckBox ChkPart_Colig 
            Alignment       =   1  'Right Justify
            Caption         =   "Part_Colig"
            Height          =   225
            Left            =   -74900
            TabIndex        =   81
            ToolTipText     =   "Participação Permanente em Coligadas ou Controladas"
            Top             =   3675
            Width           =   1695
         End
         Begin VB.CheckBox ChkDoa_Eleit 
            Alignment       =   1  'Right Justify
            Caption         =   "Doa_Eleit"
            Height          =   225
            Left            =   -74900
            TabIndex        =   80
            ToolTipText     =   "Doações a Campanhas Eleitorais"
            Top             =   3480
            Width           =   1695
         End
         Begin VB.CheckBox ChkFin 
            Alignment       =   1  'Right Justify
            Caption         =   "Fin"
            Height          =   225
            Left            =   -74900
            TabIndex        =   79
            ToolTipText     =   "FINOR/FINAM/FUNRES"
            Top             =   3285
            Width           =   1695
         End
         Begin VB.CheckBox ChkRed_Isen 
            Alignment       =   1  'Right Justify
            Caption         =   "Red_Isen"
            Height          =   225
            Left            =   -74900
            TabIndex        =   78
            ToolTipText     =   "Isenção e Redução do Imposto para Lucro Presumido"
            Top             =   3105
            Width           =   1695
         End
         Begin VB.CheckBox ChkLuc_Exp 
            Alignment       =   1  'Right Justify
            Caption         =   "Luc_Exp"
            Height          =   225
            Left            =   -74900
            TabIndex        =   77
            ToolTipText     =   "Lucro da Exploração"
            Top             =   2910
            Width           =   1695
         End
         Begin VB.CheckBox ChkAtiv_Rural 
            Alignment       =   1  'Right Justify
            Caption         =   "Ativ_Rural"
            Height          =   225
            Left            =   -74900
            TabIndex        =   76
            ToolTipText     =   "Atividade Rural"
            Top             =   2715
            Width           =   1695
         End
         Begin VB.CheckBox ChkPart_Ext 
            Alignment       =   1  'Right Justify
            Caption         =   "Part_Ext"
            Height          =   225
            Left            =   -74900
            TabIndex        =   75
            ToolTipText     =   "Participações no Exterior"
            Top             =   2535
            Width           =   1695
         End
         Begin VB.CheckBox ChkPj_Enquad 
            Alignment       =   1  'Right Justify
            Caption         =   "Pj_Enquad"
            Height          =   225
            Left            =   -74900
            TabIndex        =   74
            ToolTipText     =   "PJ Enquadrada nos artigos 48 ou 49"
            Top             =   2340
            Width           =   1695
         End
         Begin VB.CheckBox ChkOp_Vinc 
            Alignment       =   1  'Right Justify
            Caption         =   "Op_Vinc"
            Height          =   225
            Left            =   -74900
            TabIndex        =   73
            ToolTipText     =   "Operações com Pessoa Vinculada"
            Top             =   2145
            Width           =   1695
         End
         Begin VB.CheckBox ChkOp_Ext 
            Alignment       =   1  'Right Justify
            Caption         =   "Op_Ext"
            Height          =   225
            Left            =   -74900
            TabIndex        =   72
            ToolTipText     =   "Operações com o Exterior"
            Top             =   1965
            Width           =   1695
         End
         Begin VB.CheckBox ChkPart_Cons 
            Alignment       =   1  'Right Justify
            Caption         =   "Part_Cons"
            Height          =   225
            Left            =   -74900
            TabIndex        =   71
            ToolTipText     =   "Participações em Consórcios de Empresas"
            Top             =   1770
            Width           =   1695
         End
         Begin VB.CheckBox ChkAdm_Fun_Clu 
            Alignment       =   1  'Right Justify
            Caption         =   "Adm_Fun_Clu"
            Height          =   225
            Left            =   -74900
            TabIndex        =   70
            ToolTipText     =   "Administradora de Fundos e Clubes de Investimento"
            Top             =   1560
            Width           =   1695
         End
         Begin VB.TextBox TxtQte_Scp 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   -73545
            Locked          =   -1  'True
            MaxLength       =   3
            TabIndex        =   69
            ToolTipText     =   "Quantidade de SCP da PJ - Sócio Ostensivo de SCP"
            Top             =   1260
            Width           =   360
         End
         Begin VB.CheckBox ChkOptantePaes 
            Alignment       =   1  'Right Justify
            Caption         =   "Optante PAES"
            Height          =   225
            Left            =   -74900
            TabIndex        =   64
            Top             =   590
            Width           =   1695
         End
         Begin VB.CheckBox ChkOptanteRefis 
            Alignment       =   1  'Right Justify
            Caption         =   "Optante Refis"
            Height          =   225
            Left            =   -74900
            TabIndex        =   63
            Top             =   400
            Width           =   1695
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
            Left            =   90
            TabIndex        =   29
            Top             =   390
            Width           =   7185
            Begin VB.TextBox TxtEmail 
               Height          =   315
               Left            =   1080
               MaxLength       =   60
               TabIndex        =   56
               Top             =   2715
               Width           =   3780
            End
            Begin VB.TextBox TxtFax 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5610
               MaxLength       =   12
               TabIndex        =   41
               Top             =   990
               Width           =   1450
            End
            Begin VB.TextBox TxtFone 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3390
               MaxLength       =   12
               TabIndex        =   39
               Top             =   960
               Width           =   1450
            End
            Begin VB.TextBox TxtBairro 
               Height          =   315
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   49
               Top             =   2010
               Width           =   3120
            End
            Begin VB.TextBox TxtNomeDiretor 
               Height          =   315
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   52
               Top             =   2355
               Width           =   3780
            End
            Begin VB.TextBox TxtNumero 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6120
               MaxLength       =   5
               TabIndex        =   47
               Top             =   1680
               Width           =   880
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   315
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   46
               Top             =   1665
               Width           =   5070
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1080
               MaxLength       =   8
               TabIndex        =   43
               Top             =   1305
               Width           =   1000
            End
            Begin VB.TextBox TxtCrc 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1080
               MaxLength       =   11
               TabIndex        =   37
               Top             =   960
               Width           =   1450
            End
            Begin VB.TextBox TxtIeRg 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5730
               MaxLength       =   11
               TabIndex        =   35
               Top             =   615
               Width           =   1350
            End
            Begin VB.TextBox TxtCnpjCpf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1080
               MaxLength       =   11
               TabIndex        =   33
               Top             =   615
               Width           =   1680
            End
            Begin VB.TextBox TxtContabilista 
               Height          =   315
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   31
               Top             =   255
               Width           =   6000
            End
            Begin VB.TextBox TxtQualificacao 
               Height          =   315
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   60
               Top             =   3060
               Width           =   3150
            End
            Begin VB.TextBox TxtQualificacaoCod 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6270
               MaxLength       =   3
               TabIndex        =   62
               Top             =   3060
               Width           =   780
            End
            Begin VB.TextBox TxtCpfDiretor 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5400
               MaxLength       =   11
               TabIndex        =   54
               Top             =   2370
               Width           =   1680
            End
            Begin VB.TextBox TxtComplemento 
               Height          =   315
               Left            =   4185
               TabIndex        =   50
               Top             =   2010
               Width           =   2880
            End
            Begin VB.TextBox TxtQualificacaoCodDiretor 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6270
               MaxLength       =   3
               TabIndex        =   58
               Top             =   2715
               Width           =   780
            End
            Begin VB.Label LblEmail 
               AutoSize        =   -1  'True
               Caption         =   "&Email :"
               Height          =   210
               Left            =   150
               TabIndex        =   55
               Top             =   2715
               Width           =   450
            End
            Begin VB.Label LblFax 
               AutoSize        =   -1  'True
               Caption         =   "&Fax :"
               Height          =   210
               Left            =   4950
               TabIndex        =   40
               Top             =   990
               Width           =   360
            End
            Begin VB.Label LblFone 
               AutoSize        =   -1  'True
               Caption         =   "&Fone :"
               Height          =   210
               Left            =   2820
               TabIndex        =   38
               Top             =   990
               Width           =   450
            End
            Begin VB.Label LblBairro 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Left            =   150
               TabIndex        =   48
               Top             =   2010
               Width           =   525
            End
            Begin VB.Label LblDiretor 
               AutoSize        =   -1  'True
               Caption         =   "&Diretor :"
               Height          =   210
               Left            =   150
               TabIndex        =   51
               Top             =   2355
               Width           =   570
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
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2085
               TabIndex        =   44
               Top             =   1305
               Width           =   4965
            End
            Begin VB.Label LblCep 
               AutoSize        =   -1  'True
               Caption         =   "&Cep :"
               Height          =   210
               Left            =   150
               TabIndex        =   42
               Top             =   1305
               Width           =   375
            End
            Begin VB.Label LblCrc 
               AutoSize        =   -1  'True
               Caption         =   "&Crc :"
               Height          =   210
               Left            =   150
               TabIndex        =   36
               Top             =   990
               Width           =   345
            End
            Begin VB.Label LblIeRg 
               AutoSize        =   -1  'True
               Caption         =   "&Inscr.Est./Rg :"
               Height          =   210
               Left            =   4635
               TabIndex        =   34
               Top             =   615
               Width           =   1005
            End
            Begin VB.Label LblCnpjCpf 
               AutoSize        =   -1  'True
               Caption         =   "&Cpf :"
               Height          =   210
               Left            =   150
               TabIndex        =   32
               Top             =   630
               Width           =   345
            End
            Begin VB.Label LblContabilista 
               AutoSize        =   -1  'True
               Caption         =   "&Contabilista :"
               Height          =   210
               Left            =   150
               TabIndex        =   30
               Top             =   255
               Width           =   915
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&Qualif.Cont:"
               Height          =   210
               Left            =   150
               TabIndex        =   59
               Top             =   3060
               Width           =   840
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&Cod.Qualifi.Contador:"
               Height          =   210
               Left            =   4635
               TabIndex        =   61
               Top             =   3060
               Width           =   1530
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "&Cpf :"
               Height          =   210
               Left            =   4980
               TabIndex        =   53
               Top             =   2430
               Width           =   345
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Cod.Qual Diretor :"
               Height          =   210
               Left            =   4980
               TabIndex        =   57
               Top             =   2715
               Width           =   1275
            End
         End
         Begin VB.Label LblResultado 
            AutoSize        =   -1  'True
            Caption         =   "&Conta de Resultado :"
            Height          =   210
            Left            =   -71100
            TabIndex        =   106
            Top             =   1740
            Width           =   1500
         End
         Begin VB.Label LblCsll 
            AutoSize        =   -1  'True
            Caption         =   "&Conta de Csll :"
            Height          =   210
            Left            =   -71100
            TabIndex        =   108
            Top             =   2070
            Width           =   1035
         End
         Begin VB.Label LblIrpj 
            AutoSize        =   -1  'True
            Caption         =   "&Conta de Irpj :"
            Height          =   210
            Left            =   -71100
            TabIndex        =   110
            Top             =   2400
            Width           =   990
         End
         Begin VB.Label LblAliq_Csll 
            Caption         =   "Aliq_Csll :"
            Height          =   255
            Left            =   -74900
            TabIndex        =   66
            ToolTipText     =   "Quantidade de SCP da PJ - Sócio Ostensivo de SCP"
            Top             =   1020
            Width           =   1335
         End
         Begin VB.Label LblTotal580 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TOTAL : 0,00"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   8.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   315
            Left            =   -69870
            TabIndex        =   133
            Top             =   1800
            Width           =   2130
         End
         Begin VB.Label LblTotal540 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TOTAL : 0,00"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   8.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   315
            Left            =   -69870
            TabIndex        =   132
            Top             =   1800
            Width           =   2130
         End
         Begin VB.Label Label14 
            Caption         =   "Vlr.Lucro:"
            Height          =   255
            Left            =   -72960
            TabIndex        =   98
            ToolTipText     =   "Base de cálculo do IRPJ sobre o lucro real após as compensações de prejuízos - Utilizado no N500"
            Top             =   3600
            Visible         =   0   'False
            Width           =   1035
         End
         Begin VB.Label Label13 
            Caption         =   "NOIE:"
            Height          =   255
            Left            =   -71100
            TabIndex        =   104
            ToolTipText     =   "Número de Ordem do Instrumento de Escrituração"
            Top             =   1050
            Width           =   1035
         End
         Begin VB.Label Label12 
            Caption         =   "CNAE :"
            Height          =   255
            Left            =   -71100
            TabIndex        =   102
            ToolTipText     =   "Código da Atividade Econômica (CNAE-Fiscal)"
            Top             =   750
            Width           =   1035
         End
         Begin VB.Label Label11 
            Caption         =   "Cod_Nat :"
            Height          =   255
            Left            =   -71100
            TabIndex        =   100
            ToolTipText     =   "Código de natureza jurídica"
            Top             =   450
            Width           =   1035
         End
         Begin VB.Label Label10 
            Caption         =   "Qte_Scp :"
            Height          =   255
            Left            =   -74900
            TabIndex        =   68
            ToolTipText     =   "Quantidade de SCP da PJ - Sócio Ostensivo de SCP"
            Top             =   1320
            Width           =   1335
         End
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8930
         TabIndex        =   27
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
         Picture         =   "FrmContSpedEcf2024.frx":1901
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
         Picture         =   "FrmContSpedEcf2024.frx":191D
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   4100
         TabIndex        =   18
         Top             =   5850
         Width           =   4770
      End
      Begin VB.Frame Frame2 
         Height          =   5190
         Left            =   60
         TabIndex        =   0
         Top             =   150
         Width           =   3850
         Begin VB.TextBox TxtDataAbertura 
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
            Left            =   2670
            MaxLength       =   10
            TabIndex        =   16
            Top             =   4440
            Visible         =   0   'False
            Width           =   1100
         End
         Begin VB.Frame Frame4 
            Height          =   465
            Left            =   90
            TabIndex        =   7
            Top             =   3540
            Width           =   3645
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Mensal"
               Height          =   225
               Index           =   2
               Left            =   2700
               TabIndex        =   10
               Top             =   180
               Width           =   885
            End
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Anual"
               Height          =   225
               Index           =   0
               Left            =   60
               TabIndex        =   8
               Top             =   180
               Value           =   -1  'True
               Width           =   975
            End
            Begin VB.OptionButton OptPeriodo 
               Caption         =   "Trimestral"
               Height          =   225
               Index           =   1
               Left            =   1230
               TabIndex        =   9
               Top             =   180
               Width           =   1065
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Retificadora"
            Height          =   495
            Left            =   90
            TabIndex        =   2
            Top             =   3090
            Width           =   3645
            Begin VB.TextBox TxtRetificadoraRecibo 
               Height          =   315
               Left            =   2460
               TabIndex        =   6
               ToolTipText     =   "Número da Ordem do Livro Diario."
               Top             =   180
               Visible         =   0   'False
               Width           =   1110
            End
            Begin VB.OptionButton OptRetificadora 
               Caption         =   "Sim"
               Height          =   210
               Index           =   1
               Left            =   1050
               TabIndex        =   4
               Top             =   250
               Width           =   645
            End
            Begin VB.OptionButton OptRetificadora 
               Caption         =   "Não"
               Height          =   210
               Index           =   0
               Left            =   330
               TabIndex        =   3
               Top             =   250
               Value           =   -1  'True
               Width           =   645
            End
            Begin VB.Label LblRetificadoraRecibo 
               AutoSize        =   -1  'True
               Caption         =   "Recibo:"
               Height          =   210
               Left            =   1850
               TabIndex        =   5
               Top             =   210
               Visible         =   0   'False
               Width           =   540
            End
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3075
            MaxLength       =   4
            TabIndex        =   14
            Top             =   4065
            Width           =   720
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1995
            MaxLength       =   4
            TabIndex        =   12
            Top             =   4065
            Width           =   720
         End
         Begin Threed.SSCheck ChkRecuperar 
            Height          =   315
            Left            =   570
            TabIndex        =   136
            Top             =   2460
            Width           =   2355
            _Version        =   65536
            _ExtentX        =   4154
            _ExtentY        =   556
            _StockProps     =   78
            Caption         =   "RECUPERAR A ECD"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.76
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1455
            Left            =   570
            Picture         =   "FrmContSpedEcf2024.frx":1939
            Stretch         =   -1  'True
            Top             =   630
            Width           =   1605
         End
         Begin VB.Label LblDataAbertura 
            AutoSize        =   -1  'True
            Caption         =   "&Data da Abertura :"
            Height          =   210
            Left            =   500
            TabIndex        =   15
            Top             =   4440
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label LblLayOut 
            AutoSize        =   -1  'True
            BackColor       =   &H00DADFE0&
            Caption         =   "2024/2025"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   2190
            TabIndex        =   134
            Top             =   660
            Width           =   1140
         End
         Begin VB.Label LblLucro 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LUCRO REAL"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   14.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   465
            Left            =   30
            TabIndex        =   1
            Top             =   120
            Width           =   3780
         End
         Begin VB.Line Line1 
            X1              =   3390
            X2              =   3420
            Y1              =   4560
            Y2              =   4590
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   30
            TabIndex        =   25
            Top             =   4770
            Width           =   3765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2835
            TabIndex        =   13
            Top             =   4080
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo (MMAA) :"
            Height          =   210
            Left            =   500
            TabIndex        =   11
            Top             =   4080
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
         Height          =   600
         Left            =   9390
         TabIndex        =   19
         ToolTipText     =   "Sair"
         Top             =   5640
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContSpedEcf2024.frx":17FD7
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   765
         Left            =   45
         TabIndex        =   17
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5490
         Width           =   3855
         _Version        =   65536
         _ExtentX        =   6800
         _ExtentY        =   1349
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmContSpedEcf2024.frx":182F1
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
         TabIndex        =   26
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
         TabIndex        =   23
         Top             =   870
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
         Height          =   615
         Left            =   7455
         TabIndex        =   22
         Top             =   270
         Width           =   3900
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   630
         Left            =   3945
         Picture         =   "FrmContSpedEcf2024.frx":1860B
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
         Left            =   3960
         TabIndex        =   24
         Top             =   900
         Width           =   3480
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4100
         TabIndex        =   20
         Top             =   5640
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmContSpedEcf2024"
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
Dim AnoTriMes As Integer
'********************************************************************************************************************************
Dim M300_Lalur(99)    As String
Dim M300_Lalur_A(99)  As Double
Dim M300_Lalur_E(99)  As Double
Dim M500_Lalur_Sdo    As Double
Dim M350_Lacs(99)     As String
Dim M350_Lacs_A(99)   As Double
Dim M350_Lacs_E(99)   As Double
Dim M500_Lacs_Sdo     As Double
'********************************************************************************************************************************
Dim R0

Dim R0000
Dim R0001
Dim R0010
Dim R0020
Dim R0030
Dim R0035
Dim R0930
Dim R0990

Dim RC
Dim RC001
Dim RC040
Dim RC050
Dim RC100
Dim RC150
Dim RC155
Dim RC350
Dim RC355
Dim RC990

Dim RE
Dim RE001
Dim RE010
Dim RE015
Dim RE990

Dim RJ
Dim RJ001
Dim RJ050
Dim RJ051
Dim RJ053
Dim RJ100
Dim RJ990

Dim RK
Dim RK001
Dim RK030
Dim RK155
Dim RK156
Dim RK355
Dim RK356
Dim RK915
Dim RK935
Dim RK990

Dim RL
Dim RL001
Dim RL030
Dim RL100
Dim RL200
Dim RL210
Dim RL990

Dim RM
Dim RM001
Dim RM010
Dim RM030
Dim RM300
Dim RM305
Dim RM310
Dim RM312
Dim RM315
Dim RM350
Dim RM355
Dim RM360
Dim RM362
Dim RM365
Dim RM410
Dim RM415
Dim RM500
Dim RM990

Dim RN
Dim RN001
Dim RN030
Dim RN500
Dim RN620
Dim RN630
Dim RN650
Dim RN660
Dim RN670
Dim RN990

Dim RP
Dim RP001
Dim RP030
Dim RP100
Dim RP150
Dim RP200
Dim RP300
Dim RP400
Dim RP500
Dim RP990

Dim RX
Dim RX001
Dim RX990

Dim RY
Dim RY001
Dim RY540
Dim RY580
Dim RY600
Dim RY665
Dim RY671
Dim RY672
Dim RY990

Dim T1
Dim T9
'********************************************************************************************************************************
Dim WithEvents TblConsEmpresa As Recordset
Attribute TblConsEmpresa.VB_VarHelpID = -1
Dim WithEvents TblConsLivEmpresa As Recordset
Attribute TblConsLivEmpresa.VB_VarHelpID = -1
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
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
    If Not (PathExiste("F:\SpedEcf")) Then
        MkDir "F:\SpedEcf"
    End If
    TxtArquivo = UCase("F:\SPEDECF\ECF" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    CaminhoGeraTxt = UCase("ECF" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " E.Codigo       AS Codigo     ," + Chr(13)
    SQL = SQL + " E.Nome         AS Nome       ," + Chr(13)
    SQL = SQL + " E.Endereco     AS Endereco   ," + Chr(13)
    SQL = SQL + " E.Cep          AS Cep        ," + Chr(13)
    SQL = SQL + " E.Fantasia     AS Fantasia   ," + Chr(13)
    SQL = SQL + " E.Cnpj         AS Cnpj       ," + Chr(13)
    SQL = SQL + " E.Ie           AS Ie         ," + Chr(13)
    SQL = SQL + " E.Email        AS Email      ," + Chr(13)
    SQL = SQL + " E.Bairro       AS Bairro     ," + Chr(13)
    SQL = SQL + " E.Numero       AS Numero     ," + Chr(13)
    SQL = SQL + " C.Nome         AS Cidade     ," + Chr(13)
    SQL = SQL + " C.UF           AS UF         ," + Chr(13)
    SQL = SQL + " REPLACE(M.Codigo,'-','') AS Municipio  ," + Chr(13)
    SQL = SQL + " E.Fone         AS Fone       ," + Chr(13)
    SQL = SQL + " E.Tipo         AS Tipo       ," + Chr(13)
    SQL = SQL + " E.Fax          AS Fax        ," + Chr(13)
    SQL = SQL + " E.Complemento  AS Complemento," + Chr(13)
    SQL = SQL + " E.Cnae         AS Cnae       ," + Chr(13)
    SQL = SQL + " E.Imunicipal   AS Imunicipal" + Chr(13)
    SQL = SQL + " FROM Cadempresa E," + Chr(13)
    SQL = SQL + "      Cep C," + Chr(13)
    SQL = SQL + "      CadMunicipio M" + Chr(13)
    SQL = SQL + " WHERE E.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + " AND   C.UF = M.UF" + Chr(13)
    SQL = SQL + " AND   E.Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    LblEmpresa = TblWorkEmp("Empresa") + "-" + TblConsEmpresa("Nome") + vbCrLf + "CNPJ:" + TblConsEmpresa("Cnpj")
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivCadempresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If MNull(TblConsLivEmpresa("LucroPresumido")) = "X" Then
       LblLucro = "LUCRO PRESUMIDO"
       OptPeriodo(0).Enabled = False
       OptPeriodo(1).Value = True
       OptPeriodo(2).Enabled = False
    Else
        '***********************************************************
        SQL = " SELECT Apuracao FROM ContLalurCfg" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Apuracao = "A"
        If Not (TblCons.EOF) Then
           Apuracao = TblCons("Apuracao")
        End If
        Set TblCons = Nothing
        If Apuracao = "A" Then OptPeriodo(0).Value = True
        If Apuracao = "T" Then OptPeriodo(1).Value = True
        If Apuracao = "M" Then OptPeriodo(2).Value = True
    End If
    '****************************************************************************************************************************
    TxtDataInicio = "01" + Format(TblWorkEmp("Data"), "YY")
    TxtDataTermino = "12" + Format(TblWorkEmp("Data"), "YY")
    TxtDataAbertura = MDataPri(TxtDataInicio)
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
        If Not (IsNull(TblContContador("QualificacaoCodDiretor"))) Then TxtQualificacaoCodDiretor = Trim(TblContContador("QualificacaoCodDiretor")) Else TxtQualificacaoCodDiretor = ""
        If Not (IsNull(TblContContador("Qualificacao"))) Then TxtQualificacao = Trim(TblContContador("Qualificacao")) Else TxtQualificacao = ""
        If Not (IsNull(TblContContador("QualificacaoCod"))) Then TxtQualificacaoCod = Trim(TblContContador("QualificacaoCod")) Else TxtQualificacaoCod = ""
        If Not (IsNull(TblContContador("Resultado"))) Then TxtResultado = Trim(TblContContador("Resultado")) Else TxtResultado = ""
        If Not (IsNull(TblContContador("Csll"))) Then TxtCsll = Trim(TblContContador("Csll")) Else TxtCsll = ""
        If Not (IsNull(TblContContador("Irpj"))) Then TxtIrpj = Trim(TblContContador("Irpj")) Else TxtIrpj = ""
    End If
    DescricaoCep
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContSpedEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContSpedEcf = AbreTabela.SqlSELECT(SQL)
    If TblContSpedEcf.EOF Then
        Set TblContSpedEcf = Nothing
        SQL = "INSERT INTO ContSpedEcf (Empresa) VALUES (" + MSqlStr(TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
    Else
        ChkOptanteRefis = MVal(TblContSpedEcf("OptanteRefis"))
        ChkOptantePaes = MVal(TblContSpedEcf("OptantePaes"))
        ChkCaixa = MVal(TblContSpedEcf("Caixa"))
        TxtAliq_Csll = MNull(TblContSpedEcf("Ind_Aliq_Csll"))
        TxtQte_Scp = MNull(TblContSpedEcf("Ind_Qte_Scp"))
        ChkAdm_Fun_Clu = MVal(TblContSpedEcf("Ind_Adm_Fun_Clu"))
        ChkPart_Cons = MVal(TblContSpedEcf("Ind_Part_Cons"))
        ChkOp_Ext = MVal(TblContSpedEcf("Ind_Op_Ext"))
        ChkOp_Vinc = MVal(TblContSpedEcf("Ind_Op_Vinc"))
        ChkPj_Enquad = MVal(TblContSpedEcf("Ind_Pj_Enquad"))
        ChkPart_Ext = MVal(TblContSpedEcf("Ind_Part_Ext"))
        ChkAtiv_Rural = MVal(TblContSpedEcf("Ind_Ativ_Rural"))
        ChkLuc_Exp = MVal(TblContSpedEcf("Ind_Luc_Exp"))
        ChkRed_Isen = MVal(TblContSpedEcf("Ind_Red_Isen"))
        ChkFin = MVal(TblContSpedEcf("Ind_Fin"))
        ChkDoa_Eleit = MVal(TblContSpedEcf("Ind_Doa_Eleit"))
        ChkPart_Colig = MVal(TblContSpedEcf("Ind_Part_Colig"))
        ChkVend_Exp = MVal(TblContSpedEcf("Ind_Vend_Exp"))
        ChkRec_Ext = MVal(TblContSpedEcf("Ind_Rec_Ext"))
        ChkAtiv_Ext = MVal(TblContSpedEcf("Ind_Ativ_Ext"))
        ChkCom_Exp = MVal(TblContSpedEcf("Ind_Com_Exp"))
        ChkPgto_Ext = MVal(TblContSpedEcf("Ind_Pgto_Ext"))
        ChkE_Com_Ti = MVal(TblContSpedEcf("Ind_E_Com_Ti"))
        ChkRoy_Rec = MVal(TblContSpedEcf("Ind_Roy_Rec"))
        ChkRoy_Pag = MVal(TblContSpedEcf("Ind_Roy_Pag"))
        ChkRend_Serv = MVal(TblContSpedEcf("Ind_Rend_Serv"))
        ChkPgto_Rem = MVal(TblContSpedEcf("Ind_Pgto_Rem"))
        ChkInov_Tec = MVal(TblContSpedEcf("Ind_Inov_Tec"))
        ChkCap_Inf = MVal(TblContSpedEcf("Ind_Cap_Inf"))
        ChkPj_Hab = MVal(TblContSpedEcf("Ind_Pj_Hab"))
        ChkPolo_Am = MVal(TblContSpedEcf("Ind_Polo_Am"))
        ChkZon_Exp = MVal(TblContSpedEcf("Ind_Zon_Exp"))
        ChkArea_Com = MVal(TblContSpedEcf("Ind_Area_Com"))
        TxtCod_Nat = MNull(TblContSpedEcf("Cod_Nat"))
        TxtCnae_Fiscal = MNull(TblContSpedEcf("Cnae_Fiscal"))
        TxtNoie = MNull(TblContSpedEcf("Noie"))
        TxtVlrLucro = PFormat(TblContSpedEcf("VlrLucro"), "999999999#,##")
    End If
    Set TblContSpedEcf = Nothing
    '****************************************************************************************************************************
    DispSocios
    DispCnae
    DispPolitico
    '****************************************************************************************************************************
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
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCodDiretor": CpoTxt(NCpo) = TxtQualificacaoCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualificacao": CpoTxt(NCpo) = TxtQualificacao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCod": CpoTxt(NCpo) = TxtQualificacaoCod: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Resultado": CpoTxt(NCpo) = TxtResultado: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Csll": CpoTxt(NCpo) = TxtCsll: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Irpj": CpoTxt(NCpo) = TxtIrpj: CpoMas(NCpo) = "A13"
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
Private Sub OptPeriodo_Click(Index As Integer)
    If TxtDataInicio = "" Then Exit Sub
    DataInicio = MDataPri(TxtDataInicio)
    DataTermino = MDataUlt(TxtDataTermino)
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    On Error Resume Next
    If TabNavegacao.Tab = 0 Then
        TxtContabilista.SetFocus
        Exit Sub
    End If
    If TabNavegacao.Tab = 2 Then
        TxtSocio.SetFocus
        Exit Sub
    End If
    If TabNavegacao.Tab = 3 Then
        TxtCnae.SetFocus
        Exit Sub
    End If
    If TabNavegacao.Tab = 4 Then
        TxtPoliticoCnpj.SetFocus
        Exit Sub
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
        MsgInvCgcCpf = True
        GetCgcCpf = TxtCnpjCpf
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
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
        MsgInvCgcCpf = True
        GetCgcCpf = TxtCpfDiretor
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCpfDiretor.SetFocus
            Exit Sub
        End If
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
    If Left(TxtDataInicio, 2) = "01" Then
       LblDataAbertura.Visible = False
       TxtDataAbertura.Visible = False
       TxtDataAbertura = "01/01/20" + Right(TxtDataInicio, 2)
    Else
       LblDataAbertura.Visible = True
       TxtDataAbertura.Visible = True
       TxtDataAbertura = "01/" + Left(TxtDataInicio, 2) + "/20" + Right(TxtDataInicio, 2)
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
Private Sub TxtDataAbertura_GotFocus()
    TxtDataAbertura.SelStart = 0
    TxtDataAbertura.SelLength = Len(TxtDataAbertura)
    TxtDataAbertura.BackColor = &H80000016
End Sub
Private Sub TxtDataAbertura_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataAbertura_LostFocus()
    TxtDataAbertura.BackColor = &H80000005
    If TxtDataAbertura <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataAbertura: Mascara: TxtDataAbertura = MascRet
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
    GravarContador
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
Private Sub OptRetificadora_Click(Index As Integer)
    If Index = 0 Then
        LblRetificadoraRecibo.Visible = False
        TxtRetificadoraRecibo.Visible = False
    Else
        LblRetificadoraRecibo.Visible = True
        TxtRetificadoraRecibo.Visible = True
        TxtRetificadoraRecibo.SetFocus
    End If
End Sub
Private Sub TxtRetificadoraRecibo_GotFocus()
    TxtRetificadoraRecibo.SelStart = 0
    TxtRetificadoraRecibo.SelLength = Len(TxtRetificadoraRecibo)
    TxtRetificadoraRecibo.BackColor = &H80000016
End Sub
Private Sub TxtRetificadoraRecibo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRetificadoraRecibo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRetificadoraRecibo_LostFocus()
    TxtRetificadoraRecibo.BackColor = &H80000005
    GravarContador
End Sub
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Private Sub ChkOptanteRefis_Click()
    SQL = "UPDATE ContSpedEcf SET OptanteRefis = " + MSqlNum(ChkOptanteRefis) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub ChkOptantePaes_Click()
    SQL = "UPDATE ContSpedEcf SET OptantePaes = " + MSqlNum(ChkOptantePaes) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub ChkCaixa_Click()
    SQL = "UPDATE ContSpedEcf SET Caixa = " + MSqlNum(ChkCaixa) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub TxtAliq_Csll_GotFocus()
    TxtAliq_Csll.SelStart = 0
    TxtAliq_Csll.SelLength = Len(TxtAliq_Csll)
    TxtAliq_Csll.BackColor = &H80000016
End Sub
Private Sub TxtAliq_Csll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliq_Csll_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("3") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliq_Csll_LostFocus()
    TxtAliq_Csll.BackColor = &H80000005
     SQL = "UPDATE ContSpedEcf SET Ind_Aliq_Csll = " + MSqlStr(TxtAliq_Csll) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub TxtQte_Scp_GotFocus()
    TxtQte_Scp.SelStart = 0
    TxtQte_Scp.SelLength = Len(TxtQte_Scp)
    TxtQte_Scp.BackColor = &H80000016
End Sub
Private Sub TxtQte_Scp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQte_Scp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQte_Scp_LostFocus()
    TxtQte_Scp.BackColor = &H80000005
     SQL = "UPDATE ContSpedEcf SET Ind_Qte_Scp = " + MSqlStr(TxtQte_Scp) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub ChkAdm_Fun_Clu_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Adm_Fun_Clu = " + MSqlNum(ChkAdm_Fun_Clu) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPart_Cons_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Part_Cons = " + MSqlNum(ChkPart_Cons) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkOp_Ext_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Op_Ext = " + MSqlNum(ChkOp_Ext) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkOp_Vinc_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Op_Vinc = " + MSqlNum(ChkOp_Vinc) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPj_Enquad_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Pj_Enquad = " + MSqlNum(ChkPj_Enquad) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPart_Ext_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Part_Ext = " + MSqlNum(ChkPart_Ext) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkAtiv_Rural_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Ativ_Rural = " + MSqlNum(ChkAtiv_Rural) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkLuc_Exp_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Luc_Exp = " + MSqlNum(ChkLuc_Exp) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkRed_Isen_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Red_Isen = " + MSqlNum(ChkRed_Isen) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkFin_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Fin = " + MSqlNum(ChkFin) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkDoa_Eleit_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Doa_Eleit = " + MSqlNum(ChkDoa_Eleit) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPart_Colig_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Part_Colig = " + MSqlNum(ChkPart_Colig) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkVend_Exp_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Vend_Exp = " + MSqlNum(ChkVend_Exp) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkRec_Ext_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Rec_Ext = " + MSqlNum(ChkRec_Ext) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkAtiv_Ext_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Ativ_Ext = " + MSqlNum(ChkAtiv_Ext) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkCom_Exp_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Com_Exp = " + MSqlNum(ChkCom_Exp) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPgto_Ext_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Pgto_Ext = " + MSqlNum(ChkPgto_Ext) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkE_Com_Ti_Click()
SQL = "UPDATE ContSpedEcf SET Ind_E_Com_Ti = " + MSqlNum(ChkE_Com_Ti) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkRoy_Rec_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Roy_Rec = " + MSqlNum(ChkRoy_Rec) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkRoy_Pag_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Roy_Pag = " + MSqlNum(ChkRoy_Pag) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkRend_Serv_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Rend_Serv = " + MSqlNum(ChkRend_Serv) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPgto_Rem_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Pgto_Rem = " + MSqlNum(ChkPgto_Rem) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkInov_Tec_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Inov_Tec = " + MSqlNum(ChkInov_Tec) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkCap_Inf_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Cap_Inf = " + MSqlNum(ChkCap_Inf) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPj_Hab_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Pj_Hab = " + MSqlNum(ChkPj_Hab) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkPolo_Am_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Polo_Am = " + MSqlNum(ChkPolo_Am) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkZon_Exp_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Zon_Exp = " + MSqlNum(ChkZon_Exp) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub ChkArea_Com_Click()
SQL = "UPDATE ContSpedEcf SET Ind_Area_Com = " + MSqlNum(ChkArea_Com) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
 End Sub
'****************************************************************************************************************************
Private Sub TxtCod_Nat_GotFocus()
    TxtCod_Nat.SelStart = 0
    TxtCod_Nat.SelLength = Len(TxtCod_Nat)
    TxtCod_Nat.BackColor = &H80000016
End Sub
Private Sub TxtCod_Nat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCod_Nat_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCod_Nat_LostFocus()
    TxtCod_Nat.BackColor = &H80000005
     If Len(TxtCod_Nat) <> 0 Then
        TxtCod_Nat = PFormat(TxtCod_Nat, "####")
     End If
     SQL = "UPDATE ContSpedEcf SET Cod_Nat = " + MSqlStr(TxtCod_Nat) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub TxtCnae_Fiscal_GotFocus()
    TxtCnae_Fiscal.SelStart = 0
    TxtCnae_Fiscal.SelLength = Len(TxtCnae_Fiscal)
    TxtCnae_Fiscal.BackColor = &H80000016
End Sub
Private Sub TxtCnae_Fiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnae_Fiscal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnae_Fiscal_LostFocus()
    TxtCnae_Fiscal.BackColor = &H80000005
     If Len(TxtCnae_Fiscal) <> 0 Then
        TxtCnae_Fiscal = PFormat(TxtCnae_Fiscal, "#######")
     End If
     SQL = "UPDATE ContSpedEcf SET Cnae_Fiscal = " + MSqlStr(TxtCnae_Fiscal) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
Private Sub TxtNoie_GotFocus()
    TxtNoie.SelStart = 0
    TxtNoie.SelLength = Len(TxtNoie)
    TxtNoie.BackColor = &H80000016
End Sub
Private Sub TxtNoie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNoie_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNoie_LostFocus()
    TxtNoie.BackColor = &H80000005
'     If Len(TxtNoie) <> 0 Then
'        TxtNoie = PFormat(TxtNoie, "#######")
'     End If
     SQL = "UPDATE ContSpedEcf SET Noie = " + MSqlStr(TxtNoie) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
'****************************************************************************************************************************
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
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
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
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtResultado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtResultado.BackColor = &H80000005
    GravarContador
End Sub
'****************************************************************************************************************************
Private Sub TxtCsll_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCsll.SelStart = 0
    TxtCsll.SelLength = Len(TxtCsll)
    TxtCsll.BackColor = &H80000016
End Sub
Private Sub TxtCsll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCsll = ""
        FocoPoint = True
        Set Foco = Me.TxtCsll
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsll_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCsll_LostFocus()
    MensStatusBar ""
    If Len(TxtCsll) <> 0 Then
        If Len(TxtCsll) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtCsll, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtCsll = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtCsll: Mascara: TxtCsll = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtCsll) < 999999 Then
           TxtCsll = Left(CStr(MVal(TxtCsll)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtCsll)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtCsll.BackColor = &H80000005
    GravarContador
End Sub
'****************************************************************************************************************************
Private Sub TxtIrpj_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIrpj.SelStart = 0
    TxtIrpj.SelLength = Len(TxtIrpj)
    TxtIrpj.BackColor = &H80000016
End Sub
Private Sub TxtIrpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIrpj = ""
        FocoPoint = True
        Set Foco = Me.TxtIrpj
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrpj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtIrpj_LostFocus()
    MensStatusBar ""
    If Len(TxtIrpj) <> 0 Then
        If Len(TxtIrpj) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtIrpj, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtIrpj = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtIrpj: Mascara: TxtIrpj = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtIrpj) < 999999 Then
           TxtIrpj = Left(CStr(MVal(TxtIrpj)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtIrpj)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtIrpj.BackColor = &H80000005
    GravarContador
End Sub
'****************************************************************************************************************************
Private Sub TxtVlrLucro_GotFocus()
    TxtVlrLucro.SelStart = 0
    TxtVlrLucro.SelLength = Len(TxtVlrLucro)
    TxtVlrLucro.BackColor = &H80000016
End Sub
Private Sub TxtVlrLucro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrLucro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrLucro_LostFocus()
    MensStatusBar ""
    TxtVlrLucro.BackColor = &H80000005
    If MVal(TxtVlrLucro) <> 0 Then
       TxtVlrLucro = PFormat(MVal(TxtVlrLucro), "999999999#,##")
    End If
    SQL = "UPDATE ContSpedEcf SET VlrLucro = " + MSqlNum(TxtVlrLucro) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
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
Private Sub TxtSocioCpf_GotFocus()
    TxtSocioCpf.SelStart = 0
    TxtSocioCpf.SelLength = Len(TxtSocioCpf)
    TxtSocioCpf.BackColor = &H80000016
End Sub
Private Sub TxtSocioCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSocioCpf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSocioCpf_LostFocus()
    TxtSocioCpf.BackColor = &H80000005
    If Len(TxtSocioCpf) <> 0 Then
        TxtSocioCpf = PFormat(TxtSocioCpf, "{###########}")
        MsgInvCgcCpf = True
        GetCgcCpf = TxtSocioCpf
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtSocioCpf.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub ListaSocio_DblClick()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cpf = " + MSqlStr(Right(ListaSocio.List(ListaSocio.ListIndex), 11)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispSocios
End Sub
Private Sub CmdSocioAdd_Click()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cpf = " + MSqlStr(TxtSocioCpf) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContSpedEcfSocio (Empresa,Nome,Cpf) VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtSocio) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtSocioCpf) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispSocios
    '****************************************************************************************************************************
    TxtSocio.SetFocus
End Sub
Private Sub DispSocios()
    ListaSocio.Clear
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfSocio" + Chr(13)
    SQL = SQL + " WHERE Nome IS NULL OR Cpf IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfSocio" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Ms = MLeftSt(TblCons("Nome"), 47)
           Ms = Ms + TblCons("Cpf")
           ListaSocio.AddItem (Ms)
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    TxtSocio = ""
    TxtSocioCpf = ""
    TxtQte_Scp = CStr(ListaSocio.ListCount)
End Sub
'****************************************************************************************************************************
Private Sub CmdY600_Click()
    FrmContSpedEcfSocioEmp.Show
End Sub
'****************************************************************************************************************************
'************************************* CNAE *********************************************************************************
'****************************************************************************************************************************
Private Sub TxtCnae_GotFocus()
    TxtCnae.SelStart = 0
    TxtCnae.SelLength = Len(TxtCnae)
    TxtCnae.BackColor = &H80000016
End Sub
Private Sub TxtCnae_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnae_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnae_LostFocus()
    TxtCnae.BackColor = &H80000005
    If Len(TxtCnae) <> 0 Then
        TxtCnae = PFormat(TxtCnae, "{#######}")
    End If
End Sub
Private Sub TxtCnaeFat_GotFocus()
    TxtCnaeFat.SelStart = 0
    TxtCnaeFat.SelLength = Len(TxtCnaeFat)
    TxtCnaeFat.BackColor = &H80000016
End Sub
Private Sub TxtCnaeFat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnaeFat_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnaeFat_LostFocus()
    TxtCnaeFat.BackColor = &H80000005
    If Len(TxtCnaeFat) <> 0 Then
        TxtCnaeFat = PFormat(TxtCnaeFat, "{99999999#,##}")
    End If
End Sub
Private Sub CmdCalcY540_Click()
    '****************************************************************************************************************************
    If TxtCnae = "" Then
        MsgBox "Informe o CNAE", vbExclamation, "Atenção"
        TxtCnae.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " SUM(Valor01) As Valor01," + Chr(13)
    SQL = SQL + " SUM(Valor02) As Valor02," + Chr(13)
    SQL = SQL + " SUM(Valor03) As Valor03" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "         DECODE (SUBSTR(P.SpedEcf,1,13),'3.01.01.01.01',-L.Valor,0) As Valor01," + Chr(13)
    SQL = SQL + "         DECODE (P.SpedEcf,'3.01.01.01.02.01',-L.Valor,0) As Valor02," + Chr(13)
    SQL = SQL + "         DECODE (P.SpedEcf,'3.01.01.01.02.02',-L.Valor,0) As Valor03" + Chr(13)
    SQL = SQL + "       FROM ContPlano P," + Chr(13)
    SQL = SQL + "           ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "         DECODE (SUBSTR(P.SpedEcf,1,13),'3.01.01.01.01',L.Valor,0) As Valor01," + Chr(13)
    SQL = SQL + "         DECODE (P.SpedEcf,'3.01.01.01.02.01',L.Valor,0) As Valor02," + Chr(13)
    SQL = SQL + "         DECODE (P.SpedEcf,'3.01.01.01.02.02',L.Valor,0) As Valor03" + Chr(13)
    SQL = SQL + "       FROM ContPlano P," + Chr(13)
    SQL = SQL + "           ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnaeFat = MVal(TblCons("Valor01")) + MVal(TblCons("Valor02")) + MVal(TblCons("Valor03"))
    TxtCnaeFat = PFormat(CnaeFat, "{99999999#,##}")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ListaCnae_DblClick()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfCnae" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Ano = " + MSqlStr(Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + " AND   Cnae = " + MSqlStr(Left(ListaCnae.List(ListaCnae.ListIndex), 7)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispCnae
End Sub
Private Sub CmdCnaeAdd_Click()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfCnae" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Ano = " + MSqlStr(Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + " AND   Cnae = " + MSqlStr(TxtCnae) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContSpedEcfCnae (Empresa,Ano,Cnae,CnaeFat) VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "YYYY")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtCnae) + "," + Chr(13)
    SQL = SQL + MSqlNum(TxtCnaeFat) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispCnae
    '****************************************************************************************************************************
    TxtCnae.SetFocus
End Sub
Private Sub DispCnae()
    ListaCnae.Clear
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfCnae" + Chr(13)
    SQL = SQL + " WHERE Cnae IS NULL OR CnaeFat IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Total = 0
    SQL = " SELECT * FROM ContSpedEcfCnae" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Ano = " + MSqlStr(Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Ms = MLeftSt(TblCons("Cnae"), 47)
           Ms = Ms + PFormat(TblCons("CnaeFat"), "999.999.99#,##")
           ListaCnae.AddItem (Ms)
           Total = Total + MVal(TblCons("CnaeFat"))
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    TxtCnae = ""
    TxtCnaeFat = ""
    LblTotal540 = "TOTAL : " + Trim(PFormat(Total, "999.999.99#,##"))
End Sub
'****************************************************************************************************************************
'************************************* POLITICO *****************************************************************************
'****************************************************************************************************************************
Private Sub TxtPoliticoCnpj_GotFocus()
    TxtPoliticoCnpj.SelStart = 0
    TxtPoliticoCnpj.SelLength = Len(TxtPoliticoCnpj)
    TxtPoliticoCnpj.BackColor = &H80000016
End Sub
Private Sub TxtPoliticoCnpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPoliticoCnpj_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPoliticoCnpj_LostFocus()
    TxtPoliticoCnpj.BackColor = &H80000005
    If Len(TxtPoliticoCnpj) <> 0 Then
        TxtPoliticoCnpj = PFormat(TxtPoliticoCnpj, "{##############}")
        MsgInvCgcCpf = True
        GetCgcCpf = TxtPoliticoCnpj
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtPoliticoCnpj.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtPoliticoBeneficiario_GotFocus()
    TxtPoliticoBeneficiario.SelStart = 0
    TxtPoliticoBeneficiario.SelLength = Len(TxtPoliticoBeneficiario)
    TxtPoliticoBeneficiario.BackColor = &H80000016
End Sub
Private Sub TxtPoliticoBeneficiario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPoliticoBeneficiario_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPoliticoBeneficiario_LostFocus()
    TxtPoliticoBeneficiario.BackColor = &H80000005
    If Len(TxtPoliticoBeneficiario) <> 0 Then
       If TxtPoliticoBeneficiario < "01" Or TxtPoliticoBeneficiario > "03" Then
          MsgBox "Código Inválido", vbInformation, "Atenção!!!"
          TxtPoliticoBeneficiario.SetFocus
       End If
    End If
End Sub
Private Sub TxtPoliticoFormaDoacao_GotFocus()
    TxtPoliticoFormaDoacao.SelStart = 0
    TxtPoliticoFormaDoacao.SelLength = Len(TxtPoliticoFormaDoacao)
    TxtPoliticoFormaDoacao.BackColor = &H80000016
End Sub
Private Sub TxtPoliticoFormaDoacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPoliticoFormaDoacao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPoliticoFormaDoacao_LostFocus()
    TxtPoliticoFormaDoacao.BackColor = &H80000005
    If Len(TxtPoliticoFormaDoacao) <> 0 Then
       If TxtPoliticoFormaDoacao < "01" Or TxtPoliticoFormaDoacao > "07" Then
          MsgBox "Código Inválido", vbInformation, "Atenção!!!"
          TxtPoliticoFormaDoacao.SetFocus
       End If
    End If
End Sub
Private Sub TxtPoliticoValor_GotFocus()
    TxtPoliticoValor.SelStart = 0
    TxtPoliticoValor.SelLength = Len(TxtPoliticoValor)
    TxtPoliticoValor.BackColor = &H80000016
End Sub
Private Sub TxtPoliticoValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPoliticoValor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPoliticoValor_LostFocus()
    TxtPoliticoValor.BackColor = &H80000005
    If Len(TxtPoliticoValor) <> 0 Then
        TxtPoliticoValor = PFormat(TxtPoliticoValor, "{99999999#,##}")
    End If
End Sub
Private Sub ListaPolitico_DblClick()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfPolitico" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cnpj = " + MSqlStr(Mid(ListaPolitico.List(ListaPolitico.ListIndex), 1, 14)) + Chr(13)
    SQL = SQL + " AND   Beneficiario = " + MSqlStr(Mid(ListaPolitico.List(ListaPolitico.ListIndex), 21, 2)) + Chr(13)
    SQL = SQL + " AND   FormaDoacao = " + MSqlStr(Mid(ListaPolitico.List(ListaPolitico.ListIndex), 31, 2)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispPolitico
End Sub
Private Sub CmdPoliticoAdd_Click()
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfPolitico" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Cnpj = " + MSqlStr(TxtPoliticoCnpj) + Chr(13)
    SQL = SQL + " AND   Beneficiario = " + MSqlStr(TxtPoliticoBeneficiario) + Chr(13)
    SQL = SQL + " AND   FormaDoacao = " + MSqlStr(TxtPoliticoFormaDoacao) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContSpedEcfPolitico (Empresa,Cnpj,Beneficiario,FormaDoacao,Valor) VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtPoliticoCnpj) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtPoliticoBeneficiario) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtPoliticoFormaDoacao) + "," + Chr(13)
    SQL = SQL + MSqlNum(TxtPoliticoValor) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DispPolitico
    '****************************************************************************************************************************
    TxtPoliticoCnpj.SetFocus
End Sub
Private Sub DispPolitico()
    ListaPolitico.Clear
    '****************************************************************************************************************************
    SQL = " DELETE ContSpedEcfPolitico" + Chr(13)
    SQL = SQL + " WHERE Cnpj IS NULL OR Beneficiario IS NULL OR FormaDoacao IS NULL OR Valor IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Total = 0
    SQL = " SELECT * FROM ContSpedEcfPolitico" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Ms = MLeftSt(TblCons("Cnpj"), 20)
           Ms = Ms + MLeftSt(TblCons("Beneficiario"), 10)
           Ms = Ms + MLeftSt(TblCons("FormaDoacao"), 10)
           Ms = Ms + PFormat(TblCons("Valor"), "999.999.99#,##")
           ListaPolitico.AddItem (Ms)
           Total = Total + MVal(TblCons("Valor"))
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    TxtPoliticoCnpj = ""
    TxtPoliticoBeneficiario = ""
    TxtPoliticoFormaDoacao = ""
    TxtPoliticoValor = ""
    LblTotal580 = "TOTAL : " + Trim(PFormat(Total, "999.999.99#,##"))
End Sub
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    If TxtResultado = "" Then
        MsgBox "Conta Resultado Não Cadastrada", vbExclamation, "Atenção"
        Exit Sub
    End If
    '*****************************************************************************************************************************
    If TxtCsll = "" Then
        MsgBox "Conta Csll Não Cadastrada", vbExclamation, "Atenção"
        TabNavegacao.Tab = 1
        Exit Sub
    End If
    '*****************************************************************************************************************************
    If TxtIrpj = "" Then
        MsgBox "Conta Irpj Não Cadastrada", vbExclamation, "Atenção"
        TabNavegacao.Tab = 1
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    CmdImpOk.Enabled = False
    '*****************************************************************************************************************************
    GravarContador
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Dim Total                                                                       As Double
    Dim TotalST                                                                     As Double
    '*****************************************************************************************************************************
    '********************************************* EMPRESA ***********************************************************************
    '*****************************************************************************************************************************
    TabNavegacao.Tab = 0
    ArqOk = TxtArquivo
    ArqTmp = Replace(UCase(TxtArquivo), "TXT", "TMP")
    Open ArqTmp For Output As #1
    '*****************************************************************************************************************************
    Linha = 0
    LinhaAnalise = 0
    '*****************************************************************************************************************************
    '********************************************* TOTALIZADOR *******************************************************************
    '*****************************************************************************************************************************
    M500_Lalur_Sdo = 0
    M500_Lacs_Sdo = 0
    R0 = 1
    R0000 = 0
    R0001 = 0
    R0010 = 0
    R0020 = 0
    R0030 = 0
    R0035 = 0
    R0930 = 0
    R0990 = 0
    RC = 1
    RC001 = 0
    RC040 = 0
    RC050 = 0
    RC100 = 0
    RC150 = 0
    RC155 = 0
    RC350 = 0
    RC355 = 0
    RC990 = 0
    RE = 1
    RE001 = 0
    RE010 = 0
    RE015 = 0
    RE990 = 0
    RJ = 1
    RJ001 = 0
    RJ050 = 0
    RJ051 = 0
    RJ053 = 0
    RJ100 = 0
    RJ990 = 0
    RK = 1
    RK001 = 0
    RK030 = 0
    RK155 = 0
    RK156 = 0
    RK355 = 0
    RK356 = 0
    RK915 = 0
    RK935 = 0
    RK990 = 0
    RL = 1
    RL001 = 0
    RL030 = 0
    RL100 = 0
    RL200 = 0
    RL210 = 0
    RL300 = 0
    RL990 = 0
    RM = 1
    RM001 = 0
    RM010 = 0
    RM030 = 0
    RM300 = 0
    RM305 = 0
    RM310 = 0
    RM312 = 0
    RM315 = 0
    RM350 = 0
    RM355 = 0
    RM360 = 0
    RM362 = 0
    RM365 = 0
    RM410 = 0
    RM415 = 0
    RM500 = 0
    RM990 = 0
    RN = 1
    RN001 = 0
    RN030 = 0
    RN500 = 0
    RN620 = 0
    RN630 = 0
    RN650 = 0
    RN660 = 0
    RN670 = 0
    RN990 = 0
    RP = 1
    RP001 = 0
    RP030 = 0
    RP100 = 0
    RP150 = 0
    RP200 = 0
    RP300 = 0
    RP400 = 0
    RP500 = 0
    RP990 = 0
    RX = 1
    RX001 = 0
    RX990 = 0
    RY = 1
    RY001 = 0
    RY540 = 0
    RY580 = 0
    RY600 = 0
    RY665 = 0
    RY671 = 0
    RY672 = 0
    RY990 = 0
    T1 = 1
    T9 = 1
    '*****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = 0
    XTermometro.Max = 410
    DoEvents
    '*****************************************************************************************************************************
    XTermometro.Visible = True: LblLinha.Visible = True
    '*****************************************************************************************************************************
    Master = False
   'Master = True
    '*****************************************************************************************************************************
    If Desenvolvimento = True And Master = True Then
    '*************************************************************************************************************************
    'Registro_0000
    'Registro_0001
    'Registro_0010
    'Registro_0020
    'Registro_0030
    'Registro_0035
    'Registro_0930
    'Registro_0990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_C001
    'Registro_C040
    'Registro_C050
    'Registro_C100
    'Registro_C150
    'Registro_C350
    'Registro_C990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_E001
'   'Registro_E010   ' NÃO MANDAR PRIMEIRA GERAÇÃO
'   'Registro_E015   ' NÃO MANDAR PRIMEIRA GERAÇÃO
    If LblLucro = "LUCRO REAL" Then
    '   'Registro_E020   ' NÃO MANDAR PRIMEIRA GERAÇÃO
    End If
    'Registro_E990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_J001
    'Registro_J050 'J051 J053
    'Registro_J100
    'Registro_J990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_K001
    If OptPeriodo(0).Value = True Then
        For AnoTriMes = 1 To 1
            'Registro_K030
            'Registro_K155
           ''Registro_K156
            'Registro_K355
           ''Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 1
       '     Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 1
            'Registro_K935
        Next AnoTriMes
    End If
    If OptPeriodo(1).Value = True Then
        For AnoTriMes = 1 To 4
            'Registro_K030
            'Registro_K155
           ''Registro_K156
            'Registro_K355
           ''Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 4
       '     Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 4
            'Registro_K935
        Next AnoTriMes
    End If
    If OptPeriodo(2).Value = True Then
        For AnoTriMes = 1 To 12
            'Registro_K030
            'Registro_K155
           ''Registro_K156
            'Registro_K355
           ''Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 12
        '    Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 12
            'Registro_K935
        Next AnoTriMes
        AnoTriMes = 0
        'Registro_K030
        'Registro_K155
       ''Registro_K156
        'Registro_K355
       ''Registro_K356
        'Registro_K915
        'Registro_K935
    End If
    'Registro_K990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        'Registro_L001
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                 Registro_L030
                'Registro_L100
                'Registro_L200
                'Registro_L210
                'Registro_L300
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                 Registro_L030
                'Registro_L100
                'Registro_L200
                'Registro_L210
                'Registro_L300
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                 Registro_L030
                'Registro_L100
                'Registro_L200
                'Registro_L210
                'Registro_L300
            Next AnoTriMes
            AnoTriMes = 0
             Registro_L030
            'Registro_L100
            'Registro_L200
            'Registro_L210
            'Registro_L300
        End If
        'Registro_L990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        'Registro_M001
        'Registro_M010
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    'Registro_M030
                   ' Registro_M300
                  '''Registro_M305
                    'Registro_M310 'M312
                    'Registro_M315
                    'Registro_M350
                  '''Registro_M355
                    'Registro_M360 'M362
                    'Registro_M365
                    'Registro_M410
                    'Registro_M415
                    'Registro_M500
                End If
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
                If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
                If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
                If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
                '****************************************************************************************************************************
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    'Registro_M030
                   ' Registro_M300
                  '''Registro_M305
                    'Registro_M310 'M312
                    'Registro_M315
                    'Registro_M350
                  '''Registro_M355
                    'Registro_M360 'M362
                    'Registro_M365
                    'Registro_M410
                    'Registro_M415
                    'Registro_M500
                End If
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
                '****************************************************************************************************************************
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    'Registro_M030
                   ' Registro_M300
                  '''Registro_M305
                    'Registro_M310 'M312
                    'Registro_M315
                    'Registro_M350
                  '''Registro_M355
                    'Registro_M360 'M362
                    'Registro_M365
                    'Registro_M410
                    'Registro_M415
                    'Registro_M500
                End If
            Next AnoTriMes
        End If
        'Registro_M990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        'Registro_N001
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                 Registro_N030
                'Registro_N500
                'Registro_N630
                'Registro_N650
                'Registro_N670
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                 Registro_N030
                'Registro_N500
                'Registro_N630
                'Registro_N650
                'Registro_N670
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                 Registro_N030
                'Registro_N500
                'Registro_N620
                'Registro_N630
                'Registro_N650
                'Registro_N660
                'Registro_N670
            Next AnoTriMes
        End If
        'Registro_N990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO PRESUMIDO" Then
        'Registro_P001
        For AnoTriMes = 1 To 4
            'Registro_P030
            'Registro_P100
            'Registro_P150
            'Registro_P200
            'Registro_P300
            'Registro_P400
            'Registro_P500
        Next AnoTriMes
        'Registro_P990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_X001
    'Registro_X990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'Registro_Y001
    'Registro_Y540
    'Registro_Y580
    'Registro_Y600
    If LblLucro <> "LUCRO PRESUMIDO" Then
      ''Registro_Y665
       'Registro_Y671
    Else
       'Registro_Y672
    End If
    'Registro_Y990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_9001
        '*************************************************************************************************************************
        Me.Caption = Titulo
        '*************************************************************************************************************************
        Close
        '*************************************************************************************************************************
        RetVal = Shell("NOTEPAD.EXE " + ArqTmp, vbMaximizedFocus)
        '*************************************************************************************************************************
        End
        '*************************************************************************************************************************
       End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_0000
    Registro_0001
    Registro_0010
    Registro_0020
    Registro_0030
    Registro_0035
    Registro_0930
    Registro_0990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_C001
    Registro_C040
    Registro_C050
    Registro_C100
    Registro_C150
    Registro_C350
    Registro_C990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_E001
'   Registro_E010   ' NÃO MANDAR PRIMEIRA GERAÇÃO
'   Registro_E015   ' NÃO MANDAR PRIMEIRA GERAÇÃO
    If LblLucro = "LUCRO REAL" Then
    '   Registro_E020   ' NÃO MANDAR PRIMEIRA GERAÇÃO
    End If
    Registro_E990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_J001
    Registro_J050 'J051 J053
    Registro_J100
    Registro_J990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_K001
    If OptPeriodo(0).Value = True Then
        For AnoTriMes = 1 To 1
            Registro_K030
            Registro_K155
           'Registro_K156
            Registro_K355
           'Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 1
            Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 1
            Registro_K935
        Next AnoTriMes
    End If
    If OptPeriodo(1).Value = True Then
        For AnoTriMes = 1 To 4
            Registro_K030
            Registro_K155
           'Registro_K156
            Registro_K355
           'Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 4
            Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 4
            Registro_K935
        Next AnoTriMes
    End If
    If OptPeriodo(2).Value = True Then
        For AnoTriMes = 1 To 12
            Registro_K030
            Registro_K155
           'Registro_K156
            Registro_K355
           'Registro_K356
        Next AnoTriMes
        For AnoTriMes = 1 To 12
            Registro_K915
        Next AnoTriMes
        For AnoTriMes = 1 To 12
            Registro_K935
        Next AnoTriMes
        AnoTriMes = 0
        Registro_K030
        Registro_K155
       'Registro_K156
        Registro_K355
       'Registro_K356
        Registro_K915
        Registro_K935
    End If
    Registro_K990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        Registro_L001
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                Registro_L030
                Registro_L100
                Registro_L200
                Registro_L210
                Registro_L300
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                Registro_L030
                Registro_L100
                Registro_L200
                Registro_L210
                Registro_L300
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                Registro_L030
                Registro_L100
                Registro_L200
                Registro_L210
                Registro_L300
            Next AnoTriMes
            AnoTriMes = 0
            Registro_L030
            Registro_L100
            Registro_L200
            Registro_L210
            Registro_L300
        End If
        Registro_L990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        Registro_M001
        Registro_M010
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    Registro_M030
                    Registro_M300
                  ''Registro_M305
                    Registro_M310 'M312
                    Registro_M315
                    Registro_M350
                  ''Registro_M355
                    Registro_M360 'M362
                    Registro_M365
                    Registro_M410
                    Registro_M415
                    Registro_M500
                End If
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
                If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
                If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
                If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
                '****************************************************************************************************************************
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    Registro_M030
                    Registro_M300
                  ''Registro_M305
                    Registro_M310 'M312
                    Registro_M315
                    Registro_M350
                  ''Registro_M355
                    Registro_M360 'M362
                    Registro_M365
                    Registro_M410
                    Registro_M415
                    Registro_M500
                End If
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
                '****************************************************************************************************************************
                SQL = "      SELECT COUNT(*)" + Chr(13)
                SQL = SQL + "  FROM ContLalur L"
                SQL = SQL + "  LEFT JOIN ContLalurA A" + Chr(13)
                SQL = SQL + "    ON L.Registro = A.Registro" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "   AND L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                QtdRegs = TblCons(0)
                Set TblCons = Nothing
                If QtdRegs <> 0 Then
                    Registro_M030
                    Registro_M300
                  ''Registro_M305
                    Registro_M310 'M312
                    Registro_M315
                    Registro_M350
                  ''Registro_M355
                    Registro_M360 'M362
                    Registro_M365
                    Registro_M410
                    Registro_M415
                    Registro_M500
                End If
            Next AnoTriMes
        End If
        Registro_M990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO REAL" Then
        Registro_N001
        If OptPeriodo(0).Value = True Then
            For AnoTriMes = 1 To 1
                Registro_N030
                Registro_N500
                Registro_N630
                Registro_N650
                Registro_N670
            Next AnoTriMes
        End If
        If OptPeriodo(1).Value = True Then
            For AnoTriMes = 1 To 4
                Registro_N030
                Registro_N500
                Registro_N630
                Registro_N650
                Registro_N670
            Next AnoTriMes
        End If
        If OptPeriodo(2).Value = True Then
            For AnoTriMes = 1 To 12
                Registro_N030
                Registro_N500
                Registro_N620
                Registro_N630
                Registro_N650
                Registro_N660
                Registro_N670
            Next AnoTriMes
        End If
        Registro_N990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblLucro = "LUCRO PRESUMIDO" Then
        Registro_P001
        For AnoTriMes = 1 To 4
            Registro_P030
            Registro_P100
            Registro_P150
            Registro_P200
            Registro_P300
            Registro_P400
            Registro_P500
        Next AnoTriMes
        Registro_P990
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_X001
    Registro_X990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Registro_Y001
    Registro_Y540
    Registro_Y580
    Registro_Y600
    If LblLucro <> "LUCRO PRESUMIDO" Then
      'Registro_Y665
       Registro_Y671
    Else
       Registro_Y672
    End If
    Registro_Y990
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
    Print #1, "0000"; "|";                                                                                                       '01-Tipo
    Print #1, "LECF"; "|";                                                                                                       '02-Identificação do Tipo de Sped
    Print #1, "0011"; "|";                                                                                                       '03-Código da Versão do Leiaute Código da versão do leiaute conforme ato da RFB
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '04-CNPJCPF
    Print #1, TblConsEmpresa("Nome"); "|";                                                                                       '05-Nome empresarial
    If Left(TxtDataInicio, 2) = "01" Then
       Print #1, "0"; "|";                                                                                                       '06-Indicador do início do período-0 - Regular (início no primeiro dia do ano)
    Else
       Print #1, "1"; "|";
    End If
    Print #1, "0"; "|";                                                                                                          '07-Indicador de situação especial e outros eventos-0 - Normal (Sem ocorrência de situação especial ou evento)
    Print #1, "|";                                                                                                               '08-Patrimônio Remanescente Em Caso De Cisão (%)
    Print #1, "|";                                                                                                               '09-Data da Situação Especial/ Evento
    Print #1, MFormat(TxtDataAbertura, "########"); "|";                                                                         '10-Inicio
    Print #1, Replace(DataTermino, "/", ""); "|";                                                                                '11-Termino
    If OptRetificadora(0) Then
        Print #1, "N"; "|";                                                                                                      '12-Escrituração retificadora
        Print #1, "|";                                                                                                           '13-Número do Recibo Anterior
    Else
        Print #1, "S"; "|";
        Print #1, TxtRetificadoraRecibo; "|";
    End If
    If MVal(TxtQte_Scp) <> 0 Then
        Print #1, "1"; "|";                                                                                                      '14-Tipo da ECF
    Else
        Print #1, "0"; "|";
    End If
    Print #1, "|"                                                                                                                '15-Identificação da SCP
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
    Print #1, "0001"; "|";                                                                                                       '01-Tipo
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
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
Private Sub Registro_0010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0010 "
    LblMns.Caption = "REGISTRO 0010": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0010"; "|";                                                                                                       '01-Tipo
    Print #1, "|";                                                                                                               '02-Hashcode da ECF do Período Imediatamente Anterior
    Print #1, MDecode(ChkOptanteRefis, 0, "N", "S"); "|";                                                                        '03-Indicador de Optante pelo Refis
   'Print #1, MDecode(ChkOptantePaes, 0, "N", "S"); "|";                                                                         '(Eliminado) '04-Indicador de Optante pelo Paes
    If LblLucro = "LUCRO REAL" Then
        Print #1, "1"; "|";                                                                                                      '04-Forma de Tributação do Lucro (1-Real 2-Real/Arbitrado 3-Presumido/Real 4-Presumido/Real/Arbitrado 5-Presumido 6-Arbitrado 7-Presumido/Arbitrado 8-Imune de IRPJ 9-Isento do IRPJ)
    Else
        Print #1, "5"; "|";
    End If
    If OptPeriodo(0).Value = True Or OptPeriodo(2).Value = True Then
       Print #1, "A"; "|";                                                                                                       '05-Período de Apuração do IRPJ e CSLL (A oU T)
    Else
       Print #1, "T"; "|";
    End If
    Print #1, "01"; "|";                                                                                                         '06-Qualificação da Pessoa Jurídica
    Tp = ""
    If LblLucro = "LUCRO REAL" Then
        If TxtDataInicio = "0523" Then
            Print #1, "0RRR";                                                                                       '08-Indicação da Forma de Apuração da Estimativa
        Else
            If CDate(TxtDataAbertura) <= CDate("31/03/" + Right(DataInicio, 4)) Then Tp = Tp + "R" Else Tp = Tp + "0"
            If CDate(TxtDataAbertura) <= CDate("30/06/" + Right(DataInicio, 4)) Then Tp = Tp + "R" Else Tp = Tp + "0"
            If CDate(TxtDataAbertura) <= CDate("30/09/" + Right(DataInicio, 4)) Then Tp = Tp + "R" Else Tp = Tp + "0"
            Tp = Tp + "R"
        End If
    Else
        If CDate(TxtDataAbertura) <= CDate("31/03/" + Right(DataInicio, 4)) Then Tp = Tp + "P" Else Tp = Tp + "0"
        If CDate(TxtDataAbertura) <= CDate("30/06/" + Right(DataInicio, 4)) Then Tp = Tp + "P" Else Tp = Tp + "0"
        If CDate(TxtDataAbertura) <= CDate("30/09/" + Right(DataInicio, 4)) Then Tp = Tp + "P" Else Tp = Tp + "0"
        Tp = Tp + "P"
    End If
    Print #1, Tp; "|";                                                                                                           '07-Forma de Tributação no Período
    If LblLucro = "LUCRO REAL" Then
        If OptPeriodo(0).Value = True Then
            If TxtDataInicio = "0523" Then
                Print #1, "0000EEEEEEEE"; "|";                                                                                       '08-Indicação da Forma de Apuração da Estimativa
            Else
                Print #1, "EEEEEEEEEEEE"; "|";                                                                                       '08-Indicação da Forma de Apuração da Estimativa
            End If
        End If
        If OptPeriodo(1).Value = True Then
            Print #1, "|";
        End If
        If OptPeriodo(2).Value = True Then
            Print #1, "BBBBBBBBBBBB"; "|";
        End If
        Print #1, "|";                                                                                                           '09-Tipo de Escrituração
    Else
        Print #1, "|";
        Print #1, "C"; "|";
    End If
    Print #1, "|";                                                                                                               '10-Tipo de Pessoa Jurídica Imune ou Isenta
    Print #1, "|";                                                                                                               '11-Existência de Atividade Tributada pelo IRPJ para Imunes ou Isentas
    Print #1, "|";                                                                                                               '12-Apuração da CSLL para Imunes ou Isentas
    If LblLucro = "LUCRO REAL" Then
        Print #1, "|"
                                                                                                                                 '13-Ind_Rec_Receita  (branco-real 1-caixa 2-competencia)
    Else
        Print #1, MDecode(ChkCaixa, 0, "1", "2"); "|"
    End If
    R0 = R0 + 1
    R0010 = R0010 + 1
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
    Print #1, "0020"; "|";                                                                                                       '01-Tipo
    Print #1, Trim(TxtAliq_Csll); "|";                                                                                           '02-PJ Sujeita à Alíquota da CSLL - 1-9% 2-17% 3-20%
    Print #1, Trim(TxtQte_Scp); "|";                                                                                             '03-Quantidade de SCP da PJ - Sócio Ostensivo de SCP
    Print #1, MDecode(ChkAdm_Fun_Clu, 0, "N", "S"); "|";                                                                         '04-Administradora de Fundos e Clubes de Investimento
    Print #1, MDecode(ChkPart_Cons, 0, "N", "S"); "|";                                                                           '05-Participações em Consórcios de Empresas
    Print #1, MDecode(ChkOp_Ext, 0, "N", "S"); "|";                                                                              '06-Operações com o Exterior
    Print #1, MDecode(ChkOp_Vinc, 0, "N", "S"); "|";                                                                             '07-Operações com Pessoa Vinculada
    Print #1, MDecode(ChkPj_Enquad, 0, "N", "S"); "|";                                                                           '08-PJ Enquadrada nos artigos 48 ou 49
    Print #1, MDecode(ChkPart_Ext, 0, "N", "S"); "|";                                                                            '09-Participações no Exterior
    Print #1, MDecode(ChkAtiv_Rural, 0, "N", "S"); "|";                                                                          '10-Atividade Rural
    Print #1, MDecode(ChkLuc_Exp, 0, "N", "S"); "|";                                                                             '11-Lucro da Exploração
    Print #1, MDecode(ChkRed_Isen, 0, "N", "S"); "|";                                                                            '12-Isenção e Redução do Imposto para Lucro Presumido
    Print #1, MDecode(ChkFin, 0, "N", "S"); "|";                                                                                 '13-FINOR/FINAM/FUNRES
   'Print #1, MDecode(ChkDoa_Eleit, 0, "N", "S"); "|";                                                                           '(Eliminado) '14-Doações a Campanhas Eleitorais
    Print #1, MDecode(ChkPart_Colig, 0, "N", "S"); "|";                                                                          '14-Participação Permanente em Coligadas ou Controladas
   'Print #1, MDecode(ChkVend_Exp, 0, "N", "S"); "|";                                                                            '(Eliminado) ''16-PJ Efetuou Vendas a Empresa Comercial Exportadora com Fim Específico de Exportação
    Print #1, MDecode(ChkRec_Ext, 0, "N", "S"); "|";                                                                             '15-Recebimentos do Exterior ou de Não Residentes
    Print #1, MDecode(ChkAtiv_Ext, 0, "N", "S"); "|";                                                                            '16-Ativos no Exterior
   'Print #1, MDecode(ChkCom_Exp, 0, "N", "S"); "|";                                                                             '(Eliminado) ''19-PJ Comercial Exportadora
    Print #1, MDecode(ChkPgto_Ext, 0, "N", "S"); "|";                                                                            '17-Pagamentos ao Exterior ou a Não Residentes
    Print #1, MDecode(ChkE - Com_Ti, 0, "N", "S"); "|";                                                                          '18-Comércio Eletrônico e Tecnologia da Informação
    Print #1, MDecode(ChkRoy_Rec, 0, "N", "S"); "|";                                                                             '19-Royalties Recebidos do Brasil e do Exterior
    Print #1, MDecode(ChkRoy_Pag, 0, "N", "S"); "|";                                                                             '20-Royalties Pagos a Beneficiários do Brasil e do Exterior
    Print #1, MDecode(ChkRend_Serv, 0, "N", "S"); "|";                                                                           '21-Rendimentos Relativos a Serviços, Juros e Dividendos Recebidos do Brasil e do Exterior
    Print #1, MDecode(ChkPgto_Rem, 0, "N", "S"); "|";                                                                            '22-Pagamentos ou Remessas a Título de Serviços, Juros e Dividendos a Beneficiários do Brasil e do Exterior
    Print #1, MDecode(ChkInov_Tec, 0, "N", "S"); "|";                                                                            '23-Inovação Tecnológica e Desenvolvimento Tecnológico
    Print #1, MDecode(ChkCap_Inf, 0, "N", "S"); "|";                                                                             '24-Capacitação de Informática e Inclusão Digital
    Print #1, MDecode(ChkPj_Hab, 0, "N", "S"); "|";                                                                              '25-PJ Habilitada no Repes, Recap, Padis, PATVD, Reidi, Repenec, Reicomp, Retaero, Recine, Resíduos Sólidos, Recopa, Copa do Mundo, Retid, REPNBL-Redes, Reif e Olimpíadas
    Print #1, MDecode(ChkPolo_Am, 0, "N", "S"); "|";                                                                             '26-Pólo Industrial de Manaus e Amazônia Ocidental
    Print #1, MDecode(ChkZon_Exp, 0, "N", "S"); "|";                                                                             '27-Zonas de Processamento de Exportação
    Print #1, MDecode(ChkArea_Com, 0, "N", "S"); "|";                                                                            '28-Áreas de Livre Comércio
    Print #1, "N"; "|";                                                                                                          '29-Ind.Pais
    Print #1, "N"; "|";                                                                                                          '30-IND_DEREX   Declaração sobre utilização dos recursos em moeda estrangeira decorrentes do recebimento de exportações (DEREX)
    Print #1, "N"; "|"                                                                                                           '31IND_PR_TRANSF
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
Private Sub Registro_0030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0030 "
    LblMns.Caption = "REGISTRO 0030": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0030"; "|";                                                                                                       '01-Tipo
    Print #1, TxtCod_Nat; "|";                                                                                                   '02-Natureza Jurídica
    Print #1, TxtCnae_Fiscal; "|";                                                                                               '03-Código da Atividade Econômica (CNAE-Fiscal)
    Print #1, TblConsEmpresa("Endereco") + "-" + TblConsEmpresa("Complemento"); ; "|";                                           '04-Endereço
    Print #1, TblConsEmpresa("Numero"); "|";                                                                                     '05-Numero
    Print #1, "|";                                                                                                               '06-Complemento
    Print #1, TblConsEmpresa("Bairro"); "|";                                                                                     '07-Bairro/Distrito
    Print #1, TblConsEmpresa("UF"); "|";                                                                                         '08-UF
    Print #1, TblConsEmpresa("Municipio"); "|";                                                                                  '09-Código do Município
    Print #1, TblConsEmpresa("Cep"); "|";                                                                                        '10-CEP
    Print #1, TblConsEmpresa("Fone"); "|";                                                                                       '11-Telefone
    Print #1, TblConsEmpresa("Email"); "|"                                                                                       '12-Correio Eletrônico
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0030 = R0030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0035()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0035 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0035"
    LblMns.Caption = "REGISTRO 0035": DoEvents
     '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfSocio"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Cpf"
    Set TblCons_0035 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_0035.EOF) Then
        TblCons_0035.MoveFirst
        While Not (TblCons_0035.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "0035"; "|";                                                                                                       '01-Tipo
            Print #1, PFormat(TblCons_0035("Cpf"), "{##############}"); "|";                                                             '02-Identificação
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
Private Sub Registro_0930()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0930 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 0930 "
    LblMns.Caption = "REGISTRO 0930": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0930"; "|";                                                                                                       '01-Tipo
    Print #1, TxtContabilista; "|";                                                                                              '02-Nome Signatário
    Print #1, TxtCnpjCpf; "|";                                                                                                   '03-CNPJCPF
    Print #1, TxtQualificacaoCod; "|";                                                                                           '04-Qualificação do Assinante
    Print #1, TxtCrc; "|";                                                                                                       '05-CRC
    Print #1, TxtEmail; "|";                                                                                                     '06-EMAIL
    Print #1, TxtFone; "|"                                                                                                       '07-Fone
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0930 = R0930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0930"; "|";                                                                                                       '01-Tipo
    Print #1, TxtNomeDiretor; "|";                                                                                               '02-Nome Signatário
    Print #1, TxtCpfDiretor; "|";                                                                                                '03-CNPJCPF
    Print #1, TxtQualificacaoCodDiretor; "|";                                                                                    '04-Qualificação do Assinante
    Print #1, "|";                                                                                                               '05-CRC
    Print #1, TxtEmail; "|";                                                                                                     '06-EMAIL
    Print #1, TxtFone; "|"                                                                                                       '07-Fone
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0930 = R0930 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "0990"; "|";                                                                                                       '01-Tipo
    Print #1, CStr(R0); "|"                                                                                                      '02-Quantidade de Total de Registros do Bloco 0
    '****************************************************************************************************************************
    R0 = R0 + 1
    R0990 = R0990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C001 "
    LblMns.Caption = "REGISTRO C001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C001"; "|";                                                                                                       '01-Tipo
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RC = RC + 1
    RC001 = RC001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C040()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C040 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C040 "
    LblMns.Caption = "REGISTRO C040": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C040"; "|";                                                                                                       '01-Tipo
    Print #1, ""; "|";                                                                                                           '02-Hashcode ECD Utilizada
    If CDate(DataInicio) > CDate(TxtDataAbertura) Then
       Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                            '03-Data de Início da ECD
    Else
       Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
    End If
    Print #1, Format(MDataUlt(TxtDataTermino), "DDMMYYYY"); "|";                                                                 '04-Data Final da ECD
    Print #1, "|";                                                                                                               '05-Indicador de Situação Especial
    Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                          '06-Número de Inscrição do Empresário ou Sociedade Empresária no CNPJ
    Print #1, TxtNoie; "|";                                                                                                      '07-Número de Ordem do Instrumento de Escrituração
    Print #1, TblConsLivEmpresa("JuntaComercial"); "|";                                                                          '08-Nire-Número de Identificação do Registro de Empresas da Junta Comercial
    Print #1, "|";                                                                                                               '09-Natureza do livro
    Print #1, "VERSAO"; "|";                                                                                                     '10-Código da Versão do Leiaute Contábil
    Print #1, "G"; "|"                                                                                                           '11-Indicador da forma de escrituração contábil (G) - Livro Diário (Completo sem escrituração auxiliar)
    '****************************************************************************************************************************
    RC = RC + 1
    RC040 = RC040 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C050()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C050 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C050"
    LblMns.Caption = "REGISTRO C050 - Contas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SpedEcf AS Sped," + Chr(13)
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
    Set TblCons_C050 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_C050.EOF) Then
        TblCons_C050.MoveFirst
        While Not (TblCons_C050.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Len(TblCons_C050("Grupo")) = 6 Then ALoopIni = 4
            If Len(TblCons_C050("Grupo")) = 4 Then ALoopIni = 3
            If Len(TblCons_C050("Grupo")) = 3 Then ALoopIni = 2
            If Len(TblCons_C050("Grupo")) = 1 Then ALoopIni = 1
            For ALoop = ALoopIni To 1 Step -1
                SQL = " SELECT Natureza" + Chr(13)
                SQL = SQL + " FROM ContNatureza" + Chr(13)
                If ALoop = 1 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,1) = " + MSqlStr(Left(TblCons_C050("Grupo"), 1))
                If ALoop = 2 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,2) = " + MSqlStr(Left(TblCons_C050("Grupo"), 2))
                If ALoop = 3 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,4) = " + MSqlStr(Left(TblCons_C050("Grupo"), 4))
                If ALoop = 4 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,6) = " + MSqlStr(Left(TblCons_C050("Grupo"), 6))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then Exit For
            Next ALoop
            If Not (TblCons.EOF) Then
               Natureza = TblCons("Natureza")
            Else
               Natureza = ""
            End If
            Set TblCons = Nothing
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "C050"; "|";                                                                                               '01-Tipo de Registro
            If CDate(DataInicio) > CDate(TxtDataAbertura) Then
               Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                    '02-Data de Atualização
            Else
               Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
            End If
            Print #1, MNull(Natureza); "|";                                                                                      '03-Código Natureza
            If TblCons_C050("Elementar") = "E" Then
               Print #1, "A"; "|";                                                                                               '04-Sintetica/Analitica
            Else
               Print #1, "S"; "|";
            End If
            If Len(TblCons_C050("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '05-Nivel
            If Len(TblCons_C050("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_C050("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_C050("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_C050("Classificacao")) = 1 Then Print #1, "1"; "|";
            Print #1, TblCons_C050("Classificacao"); "|";                                                                        '06-Conta Analitica
            If Len(TblCons_C050("Classificacao")) = 13 Then Print #1, Left(TblCons_C050("Grupo"), 6); "|";                       '07-Grupo
            If Len(TblCons_C050("Classificacao")) = 6 Then Print #1, Left(TblCons_C050("Grupo"), 4); "|";
            If Len(TblCons_C050("Classificacao")) = 4 Then Print #1, Left(TblCons_C050("Grupo"), 2); "|";
            If Len(TblCons_C050("Classificacao")) = 2 Then Print #1, Left(TblCons_C050("Grupo"), 1); "|";
            If Len(TblCons_C050("Classificacao")) = 1 Then Print #1, "|";
            Print #1, TblCons_C050("Descricao"); "|"                                                                             '08-Descricao
            RC = RC + 1
            RC050 = RC050 + 1
            R9999 = R9999 + 1
            AnalisaLinha
           '****************************************************************************************************************************
           '********************************************* REGISTRO C051 ****************************************************************
           '****************************************************************************************************************************
            If TblCons_C050("Elementar") = "E" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Descricao" + Chr(13)
                SQL = SQL + " FROM ContSpedEcfPlano" + Chr(13)
                SQL = SQL + " WHERE Classificacao =" + MSqlStr(TblCons_C050("Sped")) + Chr(13)
                Set TblCons_C051 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons_C051.EOF) Then
                    Print #1, "|";
                    Print #1, "C051"; "|";                                                                                       '01-Tipo de Registro
                    Print #1, "10"; "|";                                                                                         '02-Codigo da Instituição
                    Print #1, "|";                                                                                               '03-CCusto
                    ClasSped = TblCons_C050("Sped")
                    Print #1, ClasSped; "|"                                                                                      '04-Conta Referencial
                    Me.Caption = "Processando : REGISTRO I050                         CONTA : " + ClasSped
                    RC = RC + 1
                    RC051 = RC051 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '****************************************************************************************************************************
                End If
                Set TblCons_C051 = Nothing
                '****************************************************************************************************************************
                '********************************************* REGISTRO C053 ****************************************************************
                '****************************************************************************************************************************
                Print #1, "|";
                Print #1, "C053"; "|";                                                                                           '01-Tipo de Registro
                If Len(TblCons_C050("Classificacao")) = 13 Then Print #1, Left(TblCons_C050("Grupo"), 6); "|";                   '02-Código de Identificação do Grupo de Conta-Subconta(s)
                If Len(TblCons_C050("Classificacao")) = 6 Then Print #1, Left(TblCons_C050("Grupo"), 4); "|";
                If Len(TblCons_C050("Classificacao")) = 4 Then Print #1, Left(TblCons_C050("Grupo"), 2); "|";
                If Len(TblCons_C050("Classificacao")) = 2 Then Print #1, Left(TblCons_C050("Grupo"), 1); "|";
                If Len(TblCons_C050("Classificacao")) = 1 Then Print #1, "|";
                Print #1, TblCons_C050("Grupo"); "|";                                                                            '03-Código da Subconta Correlatas
                Print #1, Natureza; "|"                                                                                          '04-Natureza
                RC = RC + 1
                RC053 = RC053 + 1
                R9999 = R9999 + 1
                AnalisaLinha
            End If
            '****************************************************************************************************************************
            TblCons_C050.MoveNext
        Wend
    End If
    Set TblCons_C050 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C100"
    LblMns.Caption = "REGISTRO C100 - CCustos": DoEvents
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
    Set TblCons_c100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_c100.EOF) Then
        TblCons_c100.MoveFirst
        While Not (TblCons_c100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "C100"; "|";                                                                                               '01-Tipo de Registro
            If CDate(DataInicio) > CDate(TxtDataAbertura) Then
               Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                    '02-Data Alteração
            Else
               Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
            End If
            Print #1, TblCons_c100("Codigo"); "|";                                                                               '03-Código do Centro de Custos
            Print #1, TblCons_c100("Nome"); "|"                                                                                  '04-Nome do Centro de Custos
            RC = RC + 1
            RC100 = RC100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            TblCons_c100.MoveNext
        Wend
    End If
    Set TblCons_c100 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 10
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C150 ****************************************************************
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        Me.Caption = "Processando : REGISTRO C150 "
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
            Me.Caption = "Processando : REGISTRO C150 "
            LblMns.Caption = "TOTALIZANDO - Saldos Mes :" + MesBase: DoEvents
            '************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp @@T@@ SET" + Chr(13)
            SQL = SQL + " @@T.@@Debito = @@T.@@Debito + NVL((SELECT Debito FROM  ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                                    WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                                    AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                                    AND   @@T.@@MesAno  = S.MesAno" + Chr(13)
            SQL = SQL + "                                    AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                                  )" + Chr(13)
            SQL = SQL + "                                   ,0)" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@MesAno  = X.MesAno" + Chr(13)
            SQL = SQL + "                          AND   X.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                         )"
            SQL = SQL + " AND   @@T.@@MesAno = " + MSqlStr(MesBase) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp @@T@@ SET" + Chr(13)
            SQL = SQL + " @@T.@@Credito = @@T.@@Credito + NVL((SELECT Credito FROM  ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "                                      WHERE @@T.@@Redutor = S.Redutor" + Chr(13)
            SQL = SQL + "                                      AND   @@T.@@Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "                                      AND   @@T.@@MesAno  = S.MesAno" + Chr(13)
            SQL = SQL + "                                      AND   S.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                                    )" + Chr(13)
            SQL = SQL + "                                     ,0)" + Chr(13)
            SQL = SQL + " WHERE EXISTS            (SELECT 1 FROM ContPlanoSaldo X" + Chr(13)
            SQL = SQL + "                          WHERE @@T.@@Redutor = X.Redutor" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@Empresa = X.Empresa" + Chr(13)
            SQL = SQL + "                          AND   @@T.@@MesAno  = X.MesAno" + Chr(13)
            SQL = SQL + "                          AND   X.MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + "                         )"
            SQL = SQL + " AND   @@T.@@MesAno = " + MSqlStr(MesBase) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSdoTmp T SET" + Chr(13)
            SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0)"
            AbreTabela.SqlSELECT (SQL)
        Wend
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO C150 "
        LblMns.Caption = "REGISTRO C150 - Saldos Anual": DoEvents
        '************************************************************************************************************************
        Print #1, "|";
        Print #1, "C150"; "|";                                                                                                       '01-Tipo de Registro
        If CDate(MDataPri(TxtDataInicio)) > CDate(TxtDataAbertura) Then
            Print #1, Format(MDataPri(TxtDataInicio), "DDMMYYYY"); "|";                                                              '02-DATA INICIO
        Else
            Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
        End If
        Print #1, Format(MDataUlt(TxtDataTermino), "DDMMYYYY"); "|"                                                                  '03-DATA TERMINO
        RI = RI + 1
        RC150 = RC150 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '************************************************************************************************************************
        '***************************************** REGISTRO C155 ****************************************************************
        '************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO C155"
        LblMns.Caption = "REGISTRO C155 - Saldos Anual": DoEvents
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
        Set TblCons_C155 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons_C155.EOF) Then
            TblCons_C155.MoveFirst
            While Not (TblCons_C155.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                Print #1, "|";
                Print #1, "C155"; "|";                                                                                               '01-Tipo de Registro
                Print #1, TblCons_C155("Classificacao"); "|";                                                                        '02-CLASSIFICACAO
                Print #1, "|";                                                                                                       '03-CCUSTO
                Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoInicial")), "9999999999#,##")); "|";                                   '04-SALDOINICIAL
                Print #1, MDC(TblCons_C155("SaldoInicial")); "|";                                                                    '05-SALDOINICIAL D/C
                Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '06-DEBITO
                Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|";                                             '07-CREDITO
                Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoFinal")), "9999999999#,##")); "|";                                     '08-SALDOFINAL
                Print #1, MDC(TblCons_C155("SaldoFinal")); "|";                                                                      '09-SALDOFINAL D/C
                Print #1, Trim(PFormat(Linha, "99999#")); "|"                                                                        '10-LINHA DO ECD
                RI = RI + 1
                RC155 = RC155 + 1
                R9999 = R9999 + 1
                AnalisaLinha
'''                '************************************************************************************************************************
'''                '***************************************** REGISTRO C156 ****************************************************************
'''                '************************************************************************************************************************
'''                Me.Caption = "Processando : REGISTRO C156"
'''                LblMns.Caption = "REGISTRO C156 - Saldos Anual": DoEvents
'''                '************************************************************************************************************************
'''                SQL = " SELECT Sped FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons_C155("Classificacao")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
'''                Set TblCons_C156 = AbreTabela.SqlSELECT(SQL)
'''                '************************************************************************************************************************
'''                Print #1, "|";
'''                Print #1, "C156"; "|";                                                                                               '01-Tipo de Registro
'''                Print #1, TblCons_C156("Sped"); "|";                                                                                 '02-REFERENCIAL
'''                Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '03-DEBITO
'''                Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|"                                              '04-CREDITO
'''                RI = RI + 1
'''                RC156 = RC156 + 1
'''                R9999 = R9999 + 1
'''                AnalisaLinha
'''                '************************************************************************************************************************
'''                Set TblCons_C156 = Nothing
'''                '************************************************************************************************************************
                TblCons_C155.MoveNext
            Wend
        End If
        Set TblCons_C155 = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        XTermometro.Value = XTermometro.Value + 30
        
        '****************************************************************************************************************************
    End If
    If OptPeriodo(1).Value = True Then
        For AnoTriMes = 1 To 4
            If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
            If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
            If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
            If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
            '****************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C150 "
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
                Me.Caption = "Processando : REGISTRO C150 "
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
            Me.Caption = "Processando : REGISTRO C150 "
            LblMns.Caption = "REGISTRO C150 - Saldos Anual": DoEvents
            '************************************************************************************************************************
            Print #1, "|";
            Print #1, "C150"; "|";                                                                                                       '01-Tipo de Registro
            Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-DATA INICIO
            Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|"                                                                       '03-DATA TERMINO
            RI = RI + 1
            RC150 = RC150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '************************************************************************************************************************
            '***************************************** REGISTRO C155 ****************************************************************
            '************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C155"
            LblMns.Caption = "REGISTRO C155 - Saldos Trimestral": DoEvents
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
            Set TblCons_C155 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_C155.EOF) Then
                TblCons_C155.MoveFirst
                While Not (TblCons_C155.EOF)
                    '****************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Print #1, "|";
                    Print #1, "C155"; "|";                                                                                               '01-Tipo de Registro
                    Print #1, TblCons_C155("Classificacao"); "|";                                                                        '02-CLASSIFICACAO
                    Print #1, "|";                                                                                                       '03-CCUSTO
                    Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoInicial")), "9999999999#,##")); "|";                                   '04-SALDOINICIAL
                    Print #1, MDC(TblCons_C155("SaldoInicial")); "|";                                                                    '05-SALDOINICIAL D/C
                    Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '06-DEBITO
                    Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|";                                             '07-CREDITO
                    Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoFinal")), "9999999999#,##")); "|";                                     '08-SALDOFINAL
                    Print #1, MDC(TblCons_C155("SaldoFinal")); "|";                                                                      '09-SALDOFINAL D/C
                    Print #1, Trim(PFormat(Linha, "99999#")); "|"                                                                        '10-LINHA DO ECD
                    RI = RI + 1
                    RC155 = RC155 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
'''                    '************************************************************************************************************************
'''                    '***************************************** REGISTRO C156 ****************************************************************
'''                    '************************************************************************************************************************
'''                    Me.Caption = "Processando : REGISTRO C156"
'''                    LblMns.Caption = "REGISTRO C156 - Saldos Anual": DoEvents
'''                    '************************************************************************************************************************
'''                    SQL = " SELECT Sped FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons_C155("Classificacao")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
'''                    Set TblCons_C156 = AbreTabela.SqlSELECT(SQL)
'''                    '************************************************************************************************************************
'''                    Print #1, "|";
'''                    Print #1, "C156"; "|";                                                                                               '01-Tipo de Registro
'''                    Print #1, TblCons_C156("Sped"); "|";                                                                                 '02-REFERENCIAL
'''                    Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '03-DEBITO
'''                    Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|"                                              '04-CREDITO
'''                    RI = RI + 1
'''                    RC156 = RC156 + 1
'''                    R9999 = R9999 + 1
'''                    AnalisaLinha
'''                    '************************************************************************************************************************
'''                    Set TblCons_C156 = Nothing
'''                    '************************************************************************************************************************
                    TblCons_C155.MoveNext
                Wend
            End If
            Set TblCons_C155 = Nothing
            '************************************************************************************************************************
        Next AnoTriMes
        '************************************************************************************************************************
        Termometro.Visible = False
        XTermometro.Value = XTermometro.Value + 30
        
        '****************************************************************************************************************************
    End If
    If OptPeriodo(2).Value = True Then
        For AnoTriMes = 1 To 12
            DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
            '****************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C150 "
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
                Me.Caption = "Processando : REGISTRO C150 "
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
            Me.Caption = "Processando : REGISTRO C150 "
            LblMns.Caption = "REGISTRO C150 - Saldos Anual": DoEvents
            '************************************************************************************************************************
            Print #1, "|";
            Print #1, "C150"; "|";                                                                                                       '01-Tipo de Registro
            Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-DATA INICIO
            Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|"                                                                       '03-DATA TERMINO
            RI = RI + 1
            RC150 = RC150 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '************************************************************************************************************************
            '***************************************** REGISTRO C155 ****************************************************************
            '************************************************************************************************************************
            Me.Caption = "Processando : REGISTRO C155"
            LblMns.Caption = "REGISTRO C155 - Saldos Mes :" + MesBase: DoEvents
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
            Set TblCons_C155 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_C155.EOF) Then
                TblCons_C155.MoveFirst
                While Not (TblCons_C155.EOF)
                    '****************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '****************************************************************************************************************
                    Print #1, "|";
                    Print #1, "C155"; "|";                                                                                               '01-Tipo de Registro
                    Print #1, TblCons_C155("Classificacao"); "|";                                                                        '02-CLASSIFICACAO
                    Print #1, "|";                                                                                                       '03-CCUSTO
                    Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoInicial")), "9999999999#,##")); "|";                                   '04-SALDOINICIAL
                    Print #1, MDC(TblCons_C155("SaldoInicial")); "|";                                                                    '05-SALDOINICIAL D/C
                    Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '06-DEBITO
                    Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|";                                             '07-CREDITO
                    Print #1, Trim(PFormat(Abs(TblCons_C155("SaldoFinal")), "9999999999#,##")); "|";                                     '08-SALDOFINAL
                    Print #1, MDC(TblCons_C155("SaldoFinal")); "|";                                                                      '09-SALDOFINAL D/C
                    Print #1, Trim(PFormat(Linha, "99999#")); "|"                                                                        '10-LINHA DO ECD
                    RI = RI + 1
                    RC155 = RC155 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
'''                    '************************************************************************************************************************
'''                    '***************************************** REGISTRO C156 ****************************************************************
'''                    '************************************************************************************************************************
'''                    Me.Caption = "Processando : REGISTRO C156"
'''                    LblMns.Caption = "REGISTRO C156 - Saldos Anual": DoEvents
'''                    '************************************************************************************************************************
'''                    SQL = " SELECT Sped FROM ContPlano WHERE Classificacao = " + MSqlStr(TblCons_C155("Classificacao")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
'''                    Set TblCons_C156 = AbreTabela.SqlSELECT(SQL)
'''                    '************************************************************************************************************************
'''                    Print #1, "|";
'''                    Print #1, "C156"; "|";                                                                                               '01-Tipo de Registro
'''                    Print #1, TblCons_C156("Sped"); "|";                                                                                 '02-REFERENCIAL
'''                    Print #1, Trim(PFormat(TblCons_C155("Debito"), "9999999999#,##")); "|";                                              '03-DEBITO
'''                    Print #1, Trim(PFormat(TblCons_C155("Credito"), "9999999999#,##")); "|"                                              '04-CREDITO
'''                    RI = RI + 1
'''                    RC156 = RC156 + 1
'''                    R9999 = R9999 + 1
'''                    AnalisaLinha
'''                    '************************************************************************************************************************
'''                    Set TblCons_C156 = Nothing
'''                    '************************************************************************************************************************
                    TblCons_C155.MoveNext
                Wend
            End If
            Set TblCons_C155 = Nothing
            '************************************************************************************************************************
        Next AnoTriMes
        '************************************************************************************************************************
        Termometro.Visible = False
        XTermometro.Value = XTermometro.Value + 30
        
        '****************************************************************************************************************************
    End If
End Sub
Private Sub Registro_C350()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C350 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO C350 "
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
    Set TblCons_C350 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_C350.EOF) Then
        TblCons_C350.MoveFirst
        While Not (TblCons_C350.EOF)
            '********************************************************************************************************************
            LblMns.Caption = "SALDOS - " + Format(TblCons_C350("Data"), "DDMMYYYY"): DoEvents: DoEvents
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "C350"; "|";                                                                                               '01-Tipo de Registro
            Print #1, Format(TblCons_C350("Data"), "DDMMYYYY"); "|"                                                              '02-DATA BALANCETE
            RI = RI + 1
            RC350 = RC350 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT * FROM " + Chr(13)
            SQL = SQL + "(" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Debite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_C350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + " UNION " + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.Classificacao AS Classificacao FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_C350("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + ") A" + Chr(13)
            SQL = SQL + " ORDER BY Classificacao"
            '********************************************************************************************************************
            Set TblCons_C355 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_C355.EOF) Then
                TblCons_C355.MoveFirst
                While Not (TblCons_C355.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT SUM(TotalDebito) AS TotalDebito,SUM(TotalCredito) AS TotalCredito FROM" + Chr(13)
                    SQL = SQL + " (" + Chr(13)
                    SQL = SQL + "   SELECT SUM(Valor) AS TotalDebito,0 AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_C350("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Debite = " + MSqlStr(Mid(TblCons_C355("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + "   UNION ALL" + Chr(13)
                    SQL = SQL + "   SELECT  0 AS TotalDebito,SUM(Valor) AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_C350("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Credite = " + MSqlStr(Mid(TblCons_C355("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + " ) A" + Chr(13)
                    '*************************************************************************************************************
                    Set TblCons_C355Tot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons_C355Tot.EOF) Then
                        TblCons_C355Tot.MoveFirst
                        While Not (TblCons_C355Tot.EOF)
                            '******************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " SUM(SaldoFinal) AS SaldoFinal" + Chr(13)
                            SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   Classificacao =  " + MSqlStr(TblCons_C355("Classificacao")) + Chr(13)
                            SQL = SQL + " AND   MesAno =  " + MSqlStr(Format(TblCons_C350("Data"), "MMYY"))
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            SaldoFinal = MVal(TblCons("SaldoFinal")) + MVal(TblCons_C355Tot("TotalDebito")) - MVal(TblCons_C355Tot("TotalCredito"))
                            Set TblCons = Nothing
                            '******************************************************************************************************
                            Print #1, "|";
                            Print #1, "C355"; "|";                                                                                    '01-Tipo de Registro
                            Print #1, TblCons_C355("Classificacao"); "|";                                                             '02-CLASSIFICACAO
                            Print #1, "|";                                                                                            '03-CCUSTO
                            Print #1, Trim(PFormat(Abs(SaldoFinal), "9999999999#,##")); "|";                                          '04-VALOR FINAL
                            Print #1, MDC(SaldoFinal); "|";                                                                           '05-D/C
                            Print #1, Trim(PFormat(Linha, "99999#")); "|"                                                             '06-LINHA DO ECD
                            '******************************************************************************************************
                            RI = RI + 1
                            RC355 = RC355 + 1
                            R9999 = R9999 + 1
                            AnalisaLinha
                            '******************************************************************************************************
                            TblCons_C355Tot.MoveNext
                            '******************************************************************************************************
                        Wend
                    End If
                    Set TblCons_C355Tot = Nothing
                    TblCons_C355.MoveNext
                Wend
            End If
            Set TblCons_C355 = Nothing
            TblCons_C350.MoveNext
        Wend
    End If
    Set TblCons_C350 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    
    '****************************************************************************************************************************
End Sub
Private Sub Registro_C990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "C990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RC); "|"                                                                                                      '02-Quantidade de Total de Registros do Bloco C
    '****************************************************************************************************************************
    RC990 = RC990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_E001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO E001 "
    LblMns.Caption = "REGISTRO E001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "E001"; "|";                                                                                                       '01-Tipo de Registro
    '****************************************************************************************************************************
    '********************************* BLOCO E - NÃO É OBRIGATORIO NA PRIMEIRA GERAÇÃO ******************************************
    '****************************************************************************************************************************
   'Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    Print #1, "1"; "|"
    '****************************************************************************************************************************
    RE = RE + 1
    RE001 = RE001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_E010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO E010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO E010 "
    LblMns.Caption = "REGISTRO E010": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel AS" + Chr(13)
    SQL = SQL + " SELECT *" + Chr(13)
    SQL = SQL + " FROM   ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    MesAno = " + MSqlStr(MDataAnt(TxtDataInicio)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel P SET" + Chr(13)
    SQL = SQL + " P.SaldoFinal = (SELECT SUM(V.SaldoFinal) FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel V WHERE SUBSTR(V.Classificacao,1,LENGTH(P.Classificacao)) = P.Classificacao AND V.Elementar = 'E')" + Chr(13)
    SQL = SQL + " WHERE Elementar = 'B'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "        ClassificacaoSped," + Chr(13)
    SQL = SQL + "        DescricaoSped," + Chr(13)
    SQL = SQL + "        Natureza," + Chr(13)
    SQL = SQL + "        Sum(Saldo) AS Saldo" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "             S.Classificacao AS ClassificacaoPlano," + Chr(13)
    SQL = SQL + "             S.Descricao     AS DescricaoPlano," + Chr(13)
    SQL = SQL + "             R.Classificacao AS ClassificacaoSped," + Chr(13)
    SQL = SQL + "             R.Descricao     AS DescricaoSped," + Chr(13)
    SQL = SQL + "             N.Grupo         AS NaturezaGrupo," + Chr(13)
    SQL = SQL + "             N.Natureza      AS Natureza," + Chr(13)
    SQL = SQL + "             N.Nome          AS DescricaoNatureza," + Chr(13)
    SQL = SQL + "             P.SaldoFinal    AS Saldo" + Chr(13)
    SQL = SQL + "       FROM  ContPlano S," + Chr(13)
    SQL = SQL + "             ContSpedEcfPlano R," + Chr(13)
    SQL = SQL + "             " + "T" + UsuarioCodigo + "_ContPlanoSaldoRel P," + Chr(13)
    SQL = SQL + "             ContNatureza N" + Chr(13)
    SQL = SQL + "       WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "       AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "       AND    R.Classificacao = S.SpedEcf" + Chr(13)
    SQL = SQL + "       AND    DECODE(Length(N.Grupo),1,SubStr(S.Classificacao,1,1),SubStr(S.Classificacao,1,2)) = N.Grupo" + Chr(13)
    SQL = SQL + "       AND    P.SaldoFinal <> 0" + Chr(13)
    SQL = SQL + "       AND    S.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + "       AND    S.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND    P.MesAno = " + MSqlStr(MDataAnt(TxtDataInicio)) + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + "        ClassificacaoSped," + Chr(13)
    SQL = SQL + "        DescricaoSped," + Chr(13)
    SQL = SQL + "        Natureza" + Chr(13)
    SQL = SQL + " ORDER BY ClassificacaoSped"
    '************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '************************************************************************************************************************
    Set TblCons_E010 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_E010.EOF) Then
        TblCons_E010.MoveFirst
        While Not (TblCons_E010.EOF)
            '****************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************
            Print #1, "|";
            Print #1, "E010"; "|";                                                                                               '01-Tipo de Registro
            Print #1, TblCons_E010("Natureza"); "|";                                                                             '02-Natureza da Conta
            Print #1, TblCons_E010("ClassificacaoSped"); "|";                                                                    '03-Código da Conta Referencial
            Print #1, TblCons_E010("DescricaoSped"); "|";                                                                        '04-Descrição
            Print #1, Trim(PFormat(Abs(TblCons_E010("Saldo")), "9999999999#,##")); "|";                                          '05-Saldo
            Print #1, MDC(TblCons_E010("Saldo")); "|"                                                                            '06-Saldo  D/C
            RE = RE + 1
            RE010 = RE010 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************
            TblCons_E010.MoveNext
            '****************************************************************************************************************
        Wend
    End If
    Set TblCons_E010 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    '****************************************************************************************************************************
End Sub
Private Sub Registro_E015()
    '****************************************************************************************************************************
    '********************************************* REGISTRO E015 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO E015 "
    LblMns.Caption = "REGISTRO E015": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "        Classificacao," + Chr(13)
    SQL = SQL + "        Descricao," + Chr(13)
    SQL = SQL + "        Saldo" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "             P.Classificacao," + Chr(13)
    SQL = SQL + "             P.Descricao    ," + Chr(13)
    SQL = SQL + "             S.SaldoFinal    AS Saldo" + Chr(13)
    SQL = SQL + "       FROM  ContPlano P," + Chr(13)
    SQL = SQL + "             ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "       WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "       AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "       AND    S.SaldoFinal <> 0" + Chr(13)
    SQL = SQL + "       AND    P.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + "       AND    P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND    S.MesAno = " + MSqlStr(MDataAnt(TxtDataInicio)) + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '************************************************************************************************************************
    Set TblCons_E015 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_E015.EOF) Then
        TblCons_E015.MoveFirst
        While Not (TblCons_E015.EOF)
            '****************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************
            Print #1, "|";
            Print #1, "E015"; "|";                                                                                               '01-Tipo de Registro
            Print #1, TblCons_E015("Classificacao"); "|";                                                                        '02-Código da Conta Contábil Analítica
            Print #1, "|";                                                                                                       '03-Código do Centro de Custos.
            Print #1, TblCons_E015("Descricao"); "|";                                                                            '04-Descrição
            Print #1, Trim(PFormat(Abs(TblCons_E015("Saldo")), "9999999999#,##")); "|";                                          '05-Saldo
            Print #1, MDC(TblCons_E015("Saldo")); "|"                                                                            '06-Saldo  D/C
            RE = RE + 1
            RE015 = RE015 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************
            TblCons_E015.MoveNext
            '****************************************************************************************************************
        Wend
    End If
    Set TblCons_E015 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    '****************************************************************************************************************************
End Sub
Private Sub Registro_E990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "E990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RE); "|"                                                                                                      '02-Quantidade de Total de Registros do Bloco E
    '****************************************************************************************************************************
    RE990 = RE990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_J001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO C001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J001 "
    LblMns.Caption = "REGISTRO J001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RJ = RJ + 1
    RJ001 = RJ001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J050()
    '****************************************************************************************************************************
    '********************************************* REGISTRO J050 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J050"
    LblMns.Caption = "REGISTRO J050 - Contas": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SpedEcf," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Elementar" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND   Redutor IN (SELECT Redutor"
    SQL = SQL + "                   FROM ContPlanoSaldo"
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   SubStr(MesAno,3,2) = " + MSqlStr(Right(TxtDataTermino, 2)) + Chr(13)
    SQL = SQL + "                   AND   Abs(SaldoInicial) + Debito + Credito + Abs(SaldoFinal) <> 0 " + Chr(13)
    SQL = SQL + "                   UNION " + Chr(13)
    SQL = SQL + "                   SELECT Redutor"
    SQL = SQL + "                   FROM ContPlanoSaldo"
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   AND   Elementar = 'B'" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_J050 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_J050.EOF) Then
        TblCons_J050.MoveFirst
        While Not (TblCons_J050.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Len(TblCons_J050("Grupo")) = 6 Then ALoopIni = 4
            If Len(TblCons_J050("Grupo")) = 4 Then ALoopIni = 3
            If Len(TblCons_J050("Grupo")) = 3 Then ALoopIni = 2
            If Len(TblCons_J050("Grupo")) = 1 Then ALoopIni = 1
            For ALoop = ALoopIni To 1 Step -1
                SQL = " SELECT Natureza" + Chr(13)
                SQL = SQL + " FROM ContNatureza" + Chr(13)
                If ALoop = 1 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,1) = " + MSqlStr(Left(TblCons_J050("Grupo"), 1))
                If ALoop = 2 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,2) = " + MSqlStr(Left(TblCons_J050("Grupo"), 2))
                If ALoop = 3 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,4) = " + MSqlStr(Left(TblCons_J050("Grupo"), 4))
                If ALoop = 4 Then SQL = SQL + " WHERE SUBSTR(Grupo||'      ',1,6) = " + MSqlStr(Left(TblCons_J050("Grupo"), 6))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then Exit For
            Next ALoop
            Natureza = "": If Not (TblCons.EOF) Then Natureza = MNull(TblCons("Natureza"))
            Set TblCons = Nothing
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "J050"; "|";                                                                                               '01-Tipo de Registro
            If CDate(DataInicio) > CDate(TxtDataAbertura) Then
               Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                    '02-Data de Atualização
            Else
               Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
            End If
            Print #1, Natureza; "|";                                                                                             '03-Código da Natureza
            If TblCons_J050("Elementar") = "E" Then
               Print #1, "A"; "|";                                                                                               '04-Tipo de Conta
            Else
               Print #1, "S"; "|";
            End If
            If Len(TblCons_J050("Classificacao")) = 13 Then Print #1, "5"; "|";                                                  '05-Nível da Conta
            If Len(TblCons_J050("Classificacao")) = 6 Then Print #1, "4"; "|";
            If Len(TblCons_J050("Classificacao")) = 4 Then Print #1, "3"; "|";
            If Len(TblCons_J050("Classificacao")) = 2 Then Print #1, "2"; "|";
            If Len(TblCons_J050("Classificacao")) = 1 Then Print #1, "1"; "|";
            Print #1, TblCons_J050("Classificacao"); "|";                                                                        '06-Código da Conta
            If Len(TblCons_J050("Classificacao")) = 13 Then Print #1, Left(TblCons_J050("Grupo"), 6); "|";                       '07-Grupo-Código da Conta Superior
            If Len(TblCons_J050("Classificacao")) = 6 Then Print #1, Left(TblCons_J050("Grupo"), 4); "|";
            If Len(TblCons_J050("Classificacao")) = 4 Then Print #1, Left(TblCons_J050("Grupo"), 2); "|";
            If Len(TblCons_J050("Classificacao")) = 2 Then Print #1, Left(TblCons_J050("Grupo"), 1); "|";
            If Len(TblCons_J050("Classificacao")) = 1 Then Print #1, "|";
            Print #1, TblCons_J050("Descricao"); "|"                                                                             '08-DescricaoNome da Conta
            RJ = RJ + 1
            RJ050 = RJ050 + 1
            R9999 = R9999 + 1
            AnalisaLinha
           '****************************************************************************************************************************
           '********************************************* REGISTRO J051 ****************************************************************
           '****************************************************************************************************************************
           If TblCons_J050("Elementar") = "E" Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Descricao" + Chr(13)
                SQL = SQL + " FROM ContSpedEcfPlano" + Chr(13)
                SQL = SQL + " WHERE Classificacao =" + MSqlStr(TblCons_J050("SpedEcf")) + Chr(13)
                Set TblCons_J051 = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons_J051.EOF) Then
                    Print #1, "|";
                    Print #1, "J051"; "|";                                                                                       '01-Tipo de Registro
                    Print #1, "|";                                                                                               '02-Código do Centro de Custo
                    ClasSped = TblCons_J050("SpedEcf")
                    Print #1, ClasSped; "|"                                                                                      '03-Código da Conta Referencial
                    Me.Caption = "Processando : REGISTRO J050                         CONTA : " + ClasSped
                    RJ = RJ + 1
                    RJ051 = RJ051 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '****************************************************************************************************************************
                End If
                Set TblCons_J051 = Nothing
'''                '****************************************************************************************************************************
'''                '********************************************* REGISTRO J053 ****************************************************************
'''                '****************************************************************************************************************************
'''                Print #1, "|";
'''                Print #1, "J053"; "|";                                                                                           '01-Tipo de Registro
'''                Print #1, "|";                                                                                                   '02-CCUSTO CONCENTRADOR
'''                If Len(TblCons_J050("Classificacao")) = 13 Then Print #1, Left(TblCons_J050("Grupo"), 6); "|"                    '03-AGLUTINADOR DE BALANÇO
'''                If Len(TblCons_J050("Classificacao")) = 6 Then Print #1, Left(TblCons_J050("Grupo"), 4); "|"
'''                If Len(TblCons_J050("Classificacao")) = 4 Then Print #1, Left(TblCons_J050("Grupo"), 2); "|"
'''                If Len(TblCons_J050("Classificacao")) = 2 Then Print #1, Left(TblCons_J050("Grupo"), 1); "|"
'''                If Len(TblCons_J050("Classificacao")) = 1 Then Print #1,   "|";
'''                RJ = RJ + 1
'''                RJ053 = RJ053 + 1
'''                R9999 = R9999 + 1
'''                AnalisaLinha
            End If
            '****************************************************************************************************************************
            TblCons_J050.MoveNext
        Wend
    End If
    Set TblCons_J050 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 50
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J100()
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
    'Exit Sub    ' NÃO GERAR
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '********************************************* REGISTRO J100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO J100"
    LblMns.Caption = "REGISTRO J100 - CCustos": DoEvents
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
    Set TblCons_J100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_J100.EOF) Then
        TblCons_J100.MoveFirst
        While Not (TblCons_J100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "J100"; "|";                                                                                               '01-Tipo de Registro
            If CDate(DataInicio) > CDate(TxtDataAbertura) Then
               Print #1, Format(DataInicio, "DDMMYYYY"); "|";                                                                    '02-Data da Alteração
            Else
               Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
            End If
            Print #1, TblCons_J100("Codigo"); "|";                                                                               '03-Código do Centro de Custos
            Print #1, TblCons_J100("Nome"); "|"                                                                                  '04-Nome do Centro de Custos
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
    XTermometro.Value = XTermometro.Value + 10
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_J990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO I990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "J990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RJ); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RJ990 = RJ990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_K001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO K001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K001 "
    LblMns.Caption = "REGISTRO K001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "K001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RK = RK + 1
    RK001 = RK001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_K030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO K030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K030 "
    LblMns.Caption = "REGISTRO K030": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    If TxtDataInicio = "0523" And TxtDataAbertura = "01/05/2023" Then GoTo 100
    If MDataInv(DtInicio) < MDataInv(Format(TxtDataAbertura, "MMYY")) Then Exit Sub
    '****************************************************************************************************************************
100
    Print #1, "|";
    Print #1, "K030"; "|";                                                                                                       '01-Tipo
    If CDate(MDataPri(DtInicio)) > CDate(TxtDataAbertura) Then
        Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                   '02-Data do Saldo Inicial
    Else
        Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
    End If
    Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|";                                                                      '03-Data do Saldo Final
    If OptPeriodo(0).Value = True Then
        Print #1, "A00"; "|"                                                                                                     '04-Período de Apuração
    End If
    If OptPeriodo(1).Value = True Then
        Print #1, "T" + PFormat(AnoTriMes, "##"); "|"
    End If
    If OptPeriodo(2).Value = True Then
        Print #1, "A" + PFormat(AnoTriMes, "##"); "|"
    End If
    '****************************************************************************************************************************
    RK = RK + 1
    RK030 = RK030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_K155()
    '****************************************************************************************************************************
    '********************************************* REGISTRO K155 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K155 "
    LblMns.Caption = "REGISTRO K155": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT * " + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       P.Classificacao," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "        NVL((SELECT SUM(NVL(S.Debito,0))" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "             ),0) AS Debito," + Chr(13)
    SQL = SQL + "        NVL((SELECT SUM(NVL(S.Credito,0))" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "            ),0) AS Credito," + Chr(13)
    SQL = SQL + "        NVL((SELECT NVL(S.SaldoFinal,0)" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    S.MesAno = " + MSqlStr(DtTermino) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoFinal" + Chr(13)
    SQL = SQL + "        FROM ContPlano P" + Chr(13)
    SQL = SQL + "        WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   P.Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + "        AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial<>0" + Chr(13)
    SQL = SQL + " OR    Debito <> 0" + Chr(13)
    SQL = SQL + " OR    Credito <> 0" + Chr(13)
    SQL = SQL + " OR    SaldoFinal <> 0" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_K155 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_K155.EOF) Then
        TblCons_K155.MoveFirst
        While Not (TblCons_K155.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "K155"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_K155("Classificacao"); "|";                                                                                '02-Código da Conta
            Print #1, "|";                                                                                                               '03-Código Centro Custos
            Print #1, Trim(PFormat(Abs(TblCons_K155("SaldoInicial")), "9999999999#,##")); "|";                                           '04-Valor do Saldo Inicial
            Print #1, MDC(TblCons_K155("SaldoInicial")); "|";                                                                            '05-Situação do Saldo Inicial
            Print #1, Trim(PFormat(TblCons_K155("Debito"), "9999999999#,##")); "|";                                                      '06-Valor do Total de Débitos
            Print #1, Trim(PFormat(TblCons_K155("Credito"), "9999999999#,##")); "|";                                                     '07-Valor do Total de Créditos
            Print #1, Trim(PFormat(Abs(TblCons_K155("SaldoFinal")), "9999999999#,##")); "|";                                             '08-Valor do Saldo Final
            Print #1, MDC(TblCons_K155("SaldoFinal")); "|"                                                                               '09-Situação do Saldo Final
            '********************************************************************************************************************
            RK = RK + 1
            RK155 = RK155 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            SQL = " SELECT * " + Chr(13)
            SQL = SQL + " FROM ( " + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       P.SpedEcf," + Chr(13)
            SQL = SQL + "       NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
            SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
            SQL = SQL + "            AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
            SQL = SQL + "            ),0) AS SaldoInicial," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(S.Debito,0))" + Chr(13)
            SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
            SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
            SQL = SQL + "             ),0) AS Debito," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(S.Credito,0))" + Chr(13)
            SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
            SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
            SQL = SQL + "            ),0) AS Credito," + Chr(13)
            SQL = SQL + "        NVL((SELECT NVL(S.SaldoFinal,0)" + Chr(13)
            SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
            SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
            SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
            SQL = SQL + "             AND    S.MesAno = " + MSqlStr(DtTermino) + Chr(13)
            SQL = SQL + "            ),0) AS SaldoFinal" + Chr(13)
            SQL = SQL + "        FROM ContPlano P" + Chr(13)
            SQL = SQL + "        WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "        AND   P.Redutor <> '00000-0'" + Chr(13)
            SQL = SQL + "        AND   P.GrupoGeral IN ('1','2')" + Chr(13)
            SQL = SQL + "        AND   P.Classificacao = " + MSqlStr(TblCons_K155("Classificacao")) + Chr(13)
            SQL = SQL + "      ) A" + Chr(13)
            SQL = SQL + " WHERE SaldoInicial<>0" + Chr(13)
            SQL = SQL + " OR    Debito <> 0" + Chr(13)
            SQL = SQL + " OR    Credito <> 0" + Chr(13)
            SQL = SQL + " OR    SaldoFinal <> 0" + Chr(13)
            SQL = SQL + " ORDER BY SpedEcf"
            '****************************************************************************************************************************
            Termometro.Value = 0
            Termometro.Min = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '****************************************************************************************************************************
            Set TblCons_K156 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_K156.EOF) Then
                TblCons_K156.MoveFirst
                While Not (TblCons_K156.EOF)
                    '********************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '********************************************************************************************************************
                    Print #1, "|";
                    Print #1, "K156"; "|";                                                                                                       '01-Tipo
                    Print #1, TblCons_K156("SpedEcf"); "|";                                                                                      '02-Código da Conta Referencial
                    Print #1, Trim(PFormat(Abs(TblCons_K156("SaldoInicial")), "9999999999#,##")); "|";                                           '03-Valor do SaldoInicial
                    Print #1, MDC(TblCons_K156("SaldoInicial")); "|";                                                                            '04-Situação SaldoInicial
                    Print #1, Trim(PFormat(Abs(TblCons_K156("Debito")), "9999999999#,##")); "|";                                                 '05-Valor do Debito
                    Print #1, Trim(PFormat(Abs(TblCons_K156("Credito")), "9999999999#,##")); "|";                                                '06-Valor do Credito
                    Print #1, Trim(PFormat(Abs(TblCons_K156("SaldoFinal")), "9999999999#,##")); "|";                                             '07-Valor do Saldo Final
                    Print #1, MDC(TblCons_K156("SaldoFinal")); "|"                                                                               '08-Situação do Saldo Final
                    '********************************************************************************************************************
                    RK = RK + 1
                    RK156 = RK156 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '********************************************************************************************************************
                    TblCons_K156.MoveNext
                Wend
            End If
            Set TblCons_K156 = Nothing
            '****************************************************************************************************************************
            TblCons_K155.MoveNext
        Wend
    End If
    Set TblCons_K155 = Nothing
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_K355()
    '****************************************************************************************************************************
    '********************************************* REGISTRO K355 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K355 "
    LblMns.Caption = "REGISTRO K355": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT Classificacao,SaldoInicial-Debito+Credito AS SaldoFinal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Classificacao," + Chr(13)
    SQL = SQL + "               NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "               FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = S.Redutor" + Chr(13)
    SQL = SQL + "               AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "               ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Debito," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Credito" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedEcfPlano S" + Chr(13)
    SQL = SQL + "       WHERE P.SpedEcf = S.Classificacao" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   P.Redutor <> '00000-0'" + Chr(13)
   'SQL = SQL + "       AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "       AND   S.Natureza = '04'" + Chr(13)
    SQL = SQL + "       ) A" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial-Debito+Credito <> 0" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_K355 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_K355.EOF) Then
        TblCons_K355.MoveFirst
        While Not (TblCons_K355.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "K355"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_K355("Classificacao"); "|";                                                                                '02-Código da Conta
            Print #1, "|";                                                                                                               '03-Centro de Custos
            Print #1, Trim(PFormat(Abs(TblCons_K355("SaldoFinal")), "9999999999#,##")); "|";                                             '04-Valor do Saldo Final
            Print #1, MDC(TblCons_K355("SaldoFinal")); "|"                                                                               '05-Situação do Saldo Final
            '********************************************************************************************************************
            RK = RK + 1
            RK355 = RK355 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            
           
    SQL = " SELECT SpedEcf,SUM(SaldoInicial-Debito+Credito) AS SaldoFinal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.SpedEcf," + Chr(13)
    SQL = SQL + "               NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "               FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = S.Redutor" + Chr(13)
    SQL = SQL + "               AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "               ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Debito," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Credito" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedEcfPlano S" + Chr(13)
    SQL = SQL + "       WHERE P.SpedEcf = S.Classificacao" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   P.Classificacao = " + MSqlStr(TblCons_K355("Classificacao")) + Chr(13)
    SQL = SQL + "       AND   SUBSTR(P.Classificacao,1,1) <> '9'" + Chr(13)
    SQL = SQL + "       AND   S.Natureza = '04'" + Chr(13)
    SQL = SQL + "       ) A" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial-Debito+Credito <> 0" + Chr(13)
    SQL = SQL + " GROUP BY SpedEcf"
    SQL = SQL + " ORDER BY SpedEcf"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_K356 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_K356.EOF) Then
        TblCons_K356.MoveFirst
        While Not (TblCons_K356.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "K356"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_K356("SpedEcf"); "|";                                                                                      '02-Código da Conta Referencial
            Print #1, Trim(PFormat(Abs(TblCons_K356("SaldoFinal")), "9999999999#,##")); "|";                                             '03-Valor do Saldo Final
            Print #1, MDC(TblCons_K356("SaldoFinal")); "|"                                                                               '04-Situação do Saldo Final
            '********************************************************************************************************************
            RK = RK + 1
            RK356 = RK356 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_K356.MoveNext
        Wend
    End If
    Set TblCons_K356 = Nothing
    '****************************************************************************************************************************

            
            
            
            
            
            
            
            TblCons_K355.MoveNext
        Wend
    End If
    Set TblCons_K355 = Nothing
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_K915()
    '*****************************************************************************************************************************
    '********************************************* REGISTRO K915 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K915 "
    LblMns.Caption = "REGISTRO K915": DoEvents
    '*****************************************************************************************************************************
    If ChkRecuperar.Value = False Then Exit Sub
    '*****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2): Per = "A00"
    End If
    '*****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2): Per = "T01"
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2): Per = "T02"
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2): Per = "T03"
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2): Per = "T04"
    End If
    '*****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2): Per = "A" + PFormat(AnoTriMes, "##")
    End If
    '*****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '*****************************************************************************************************************************
    SQL = " SELECT * " + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       P.Classificacao," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "        NVL((SELECT SUM(NVL(S.Debito,0))" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "             ),0) AS Debito," + Chr(13)
    SQL = SQL + "        NVL((SELECT SUM(NVL(S.Credito,0))" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    SUBSTR(S.MesAno,3,2)||SubsTr(S.MesAno,1,2) BETWEEN " + MSqlStr(MDataInv(DtInicio)) + " AND " + MSqlStr(MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "            ),0) AS Credito," + Chr(13)
    SQL = SQL + "        NVL((SELECT NVL(S.SaldoFinal,0)" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    S.MesAno = " + MSqlStr(DtTermino) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoFinal" + Chr(13)
    SQL = SQL + "        FROM ContPlano P" + Chr(13)
    SQL = SQL + "        WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   P.Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + "        AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "      ) A " + Chr(13)
    SQL = SQL + " WHERE SaldoInicial<>0" + Chr(13)
    SQL = SQL + " OR    Debito <> 0" + Chr(13)
    SQL = SQL + " OR    Credito <> 0" + Chr(13)
    SQL = SQL + " OR    SaldoFinal <> 0" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '*****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCons_K915 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_K915.EOF) Then
        TblCons_K915.MoveFirst
        While Not (TblCons_K915.EOF)
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            Print #1, "|";
            Print #1, "K915"; "|";                                                                                                                    '01-Tipo
            Print #1, Per; "|";                                                                                                                       '02-Periodo
            Print #1, TblCons_K915("Classificacao"); "|";                                                                                             '03-Código Da Conta
            Print #1, "|";                                                                                                                            '04-Código Centro Custos
            Print #1, "REGRA_COMPATIBILIDADE_K915_E155"; "|";                                                                                         '05-Regra de Identificacao
            Print #1, "|";                                                                                                                            '06-
            Print #1, "|";                                                                                                                            '07-
            Print #1, "|";                                                                                                                            '08-
            Print #1, "|";                                                                                                                            '09-
            Print #1, "|";                                                                                                                            '10-
            Print #1, "|";                                                                                                                            '11-
            Print #1, Trim(PFormat(Abs(TblCons_K915("SaldoInicial")), "9999999999#,##")); "|";                                                        '12-Valor Do Saldo Inicial
            Print #1, MDC(TblCons_K915("SaldoInicial")); "|";                                                                                         '13-Situação Do Saldo Inicial
            Print #1, Trim(PFormat(TblCons_K915("Debito"), "9999999999#,##")); "|";                                                                   '14-Valor Do Total de DéBITos
            Print #1, Trim(PFormat(TblCons_K915("Credito"), "9999999999#,##")); "|";                                                                  '15-Valor Do Total de Créditos
            Print #1, Trim(PFormat(Abs(TblCons_K915("SaldoFinal")), "9999999999#,##")); "|";                                                          '16-Valor Do Saldo Final
            Print #1, MDC(TblCons_K915("SaldoFinal")); "|";                                                                                           '17-Situação Do Saldo Final
            Print #1, "NAO EXISTE JUSTIFICATIVA PARA ESTA CONTA"; "|"                                                                                 '18-Justificativa
           ' |K915|T01|11010100005-1||REGRA_COMPATIBILIDADE_K915_E155|||||||41595,27|D|96720|98613,32|39701,95|D|NAO EXISTE JUSTIFICATIVA PARA ESTA CONTA|
            '*********************************************************************************************************************
            RK = RK + 1
            RK915 = RK915 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            TblCons_K915.MoveNext
        Wend
    End If
    Set TblCons_K915 = Nothing
    '*****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_K935()
    '*****************************************************************************************************************************
    '********************************************* REGISTRO K935 *****************************************************************
    '*****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO K935 "
    LblMns.Caption = "REGISTRO K935": DoEvents
  '*****************************************************************************************************************************
    If ChkRecuperar.Value = False Then Exit Sub
    '*****************************************************************************************************************************
          If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2): Per = "A00"
    End If
    '*****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2): Per = "T01"
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2): Per = "T02"
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2): Per = "T03"
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2): Per = "T04"
    End If
    '*****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2): Per = "A" + PFormat(AnoTriMes, "##")
    End If
    '*****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '*****************************************************************************************************************************
    SQL = " SELECT Classificacao,SaldoInicial-Debito+Credito AS SaldoFinal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       P.Classificacao," + Chr(13)
    SQL = SQL + "               NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "               FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = S.Redutor" + Chr(13)
    SQL = SQL + "               AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "               ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Debito," + Chr(13)
    SQL = SQL + "               NVL((SELECT SUM(NVL(L.Valor,0))" + Chr(13)
    SQL = SQL + "               FROM   ContLancamento L" + Chr(13)
    SQL = SQL + "               WHERE  P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "               AND    P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "               AND    L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "               AND    L.Lote <> '999999'" + Chr(13)
    SQL = SQL + "               ),0) AS Credito" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedEcfPlano S" + Chr(13)
    SQL = SQL + "       WHERE P.SpedEcf = S.Classificacao" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   P.Redutor <> '00000-0'" + Chr(13)
   'SQL = SQL + "       AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "       AND   S.Natureza = '04'" + Chr(13)
    SQL = SQL + "       ) A" + Chr(13)
    SQL = SQL + " WHERE SaldoInicial-Debito+Credito <> 0" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao"
    '*****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblCons_K935 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_K935.EOF) Then
        TblCons_K935.MoveFirst
        While Not (TblCons_K935.EOF)
            '*********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '*********************************************************************************************************************
            Print #1, "|";
            Print #1, "K935"; "|";                                                                                                                    '01-Tipo
            Print #1, Per; "|";                                                                                                                       '02-Periodo
            Print #1, TblCons_K935("Classificacao"); "|";                                                                                             '03-Código Da Conta
            Print #1, "|";                                                                                                                            '04-Centro de Custos
            Print #1, "REGRA_COMPATIBILIDADE_K355_E355"; "|";                                                                                         '05-Regra de Identificacao
            Print #1, "|";                                                                                                                            '06-
            Print #1, "|";                                                                                                                            '07-
            Print #1, Trim(PFormat(Abs(TblCons_K935("SaldoFinal")), "9999999999#,##")); "|";                                                          '08-Valor Do Saldo Final
            Print #1, MDC(TblCons_K935("SaldoFinal")); "|";                                                                                           '09-Situação Do Saldo Final
            Print #1, "NAO EXISTE JUSTIFICATIVA PARA ESTA CONTA"; "|"                                                                                 '10-Justificativa
            ' |K935|T01|31010100201-1||REGRA_COMPATIBILIDADE_K355_E355|||1665|D|SEM JUSTIFICATIVA PARA CONTA|
            '*********************************************************************************************************************
            RK = RK + 1
            RK935 = RK935 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            TblCons_K935.MoveNext
        Wend
    End If
    Set TblCons_K935 = Nothing
    '*****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '*****************************************************************************************************************************
End Sub
Private Sub Registro_K990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO K990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "K990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RK); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RK990 = RK990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_L001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L001 "
    LblMns.Caption = "REGISTRO L001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "L001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RL = RL + 1
    RL001 = RL001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L030 "
    LblMns.Caption = "REGISTRO L030": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If AnoTriMes = 0 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    If CDate(MDataPri(DtInicio)) < CDate(TxtDataAbertura) Then DtInicio = TxtDataAbertura
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "L030"; "|";                                                                                                       '01-Tipo
    Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-Data do Saldo Inicial
    Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|";                                                                      '03-Data do Saldo Final
    If OptPeriodo(0).Value = True Then
        Print #1, "A00"; "|"                                                                                                     '04-Período de Apuração
    End If
    If OptPeriodo(1).Value = True Then
        Print #1, "T" + PFormat(AnoTriMes, "##"); "|"
    End If
    If OptPeriodo(2).Value = True Then
        Print #1, "A" + PFormat(AnoTriMes, "##"); "|"
    End If
    '****************************************************************************************************************************
    RL = RL + 1
    RL030 = RL030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L100 "
    LblMns.Caption = "REGISTRO L100": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " V.SpedEcf," + Chr(13)
    SQL = SQL + "  Sum(V.SaldoInicial) AS SaldoInicial," + Chr(13)
    SQL = SQL + "  Sum(V.Debito) AS Debito," + Chr(13)
    SQL = SQL + "  Sum(V.Credito) AS Credito," + Chr(13)
    SQL = SQL + "  Sum(V.SaldoFinal) AS SaldoFinal," + Chr(13)
    SQL = SQL + " S.Classificacao," + Chr(13)
    SQL = SQL + " S.Descricao," + Chr(13)
    SQL = SQL + " S.Ordem," + Chr(13)
    SQL = SQL + " S.Tipo," + Chr(13)
    SQL = SQL + " S.Superior," + Chr(13)
    SQL = SQL + " S.Nivel," + Chr(13)
    SQL = SQL + " S.Natureza" + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       P.SpedEcf," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoInicial," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.Debito,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno " + MSqlStrBt(Right(DtInicio, 2) + Left(DtInicio, 2), Right(DtTermino, 2) + Left(DtTermino, 2)) + Chr(13)
    SQL = SQL + "            ),0) AS Debito," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.Credito,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno " + MSqlStrBt(Right(DtInicio, 2) + Left(DtInicio, 2), Right(DtTermino, 2) + Left(DtTermino, 2)) + Chr(13)
    SQL = SQL + "            ),0) AS Credito," + Chr(13)
    SQL = SQL + "        NVL((SELECT NVL(S.SaldoFinal,0)" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    S.MesAno = " + MSqlStr(DtTermino) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoFinal" + Chr(13)
    SQL = SQL + "        FROM ContPlano P" + Chr(13)
    SQL = SQL + "        WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   P.Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + "        AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "      ) V," + Chr(13)
    SQL = SQL + "      ContSpedEcfPlano S" + Chr(13)
    SQL = SQL + " WHERE V.SpedEcf = S.Classificacao" + Chr(13)
    SQL = SQL + " AND   (SaldoInicial <> 0" + Chr(13)
    SQL = SQL + "        OR" + Chr(13)
    SQL = SQL + "        SaldoFinal <> 0" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + "  GROUP BY" + Chr(13)
    SQL = SQL + "           V.SpedEcf," + Chr(13)
    SQL = SQL + "           S.Classificacao," + Chr(13)
    SQL = SQL + "           S.Descricao," + Chr(13)
    SQL = SQL + "           S.Ordem," + Chr(13)
    SQL = SQL + "           S.Tipo," + Chr(13)
    SQL = SQL + "           S.Superior," + Chr(13)
    SQL = SQL + "           S.Nivel," + Chr(13)
    SQL = SQL + "           S.Natureza" + Chr(13)
    SQL = SQL + "  ORDER BY Classificacao" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_L100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_L100.EOF) Then
        TblCons_L100.MoveFirst
        While Not (TblCons_L100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "L100"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_L100("SpedEcf"); "|";                                                                                      '02-Código da Conta Referencial
            Print #1, Replace(TblCons_L100("Descricao"), Chr(191), Chr(150)); "|";                                                       '03-Descrição
            Print #1, TblCons_L100("Tipo"); "|";                                                                                         '04-Tipo de Conta
            Print #1, TblCons_L100("Nivel"); "|";                                                                                        '05-Nível da Conta
            Print #1, TblCons_L100("Natureza"); "|";                                                                                     '06-Natureza da Conta
            Print #1, TblCons_L100("Superior"); "|";                                                                                     '07-Código conta superior
            Print #1, Trim(PFormat(Abs(TblCons_L100("SaldoInicial")), "9999999999#,##")); "|";                                           '08-Valor do Saldo Inicial
            Print #1, MDC(TblCons_L100("SaldoInicial")); "|";                                                                            '09-Situação do Saldo Inicial
            Print #1, Trim(PFormat(Abs(TblCons_L100("Debito")), "9999999999#,##")); "|";                                                 '10-Valor do Debito
            Print #1, Trim(PFormat(Abs(TblCons_L100("Credito")), "9999999999#,##")); "|";                                                '11-Valor do Credito
            Print #1, Trim(PFormat(Abs(TblCons_L100("SaldoFinal")), "9999999999#,##")); "|";                                             '12-Valor do Saldo Final
            Print #1, MDC(TblCons_L100("SaldoFinal")); "|"                                                                               '13-Situação do Saldo Final
            '********************************************************************************************************************
            RL = RL + 1
            RL100 = RL100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_L100.MoveNext
        Wend
    End If
    Set TblCons_L100 = Nothing
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L200()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L200 "
    LblMns.Caption = "REGISTRO L200": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "L200"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "1"; "|"                                                                                                           '02-Método de Avaliação do Estoque Final - 1 - Custo Médio Ponderado
    '****************************************************************************************************************************
    RL = RL + 1
    RL200 = RL200 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L210()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L210 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L210 "
    LblMns.Caption = "REGISTRO L210": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SUM(Credite)-Sum(Debite) AS SaldoFinal" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       L.Valor AS Debite," + Chr(13)
    SQL = SQL + "       0 AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamica D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamica = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       0 AS Debite," + Chr(13)
    SQL = SQL + "       L.Valor AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamica D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamica = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       ) A" + Chr(13)
    SQL = SQL + " GROUP BY Codigo," + Chr(13)
    SQL = SQL + "          Descricao" + Chr(13)
    SQL = SQL + " ORDER BY Codigo" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_L210 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_L210.EOF) Then
        TblCons_L210.MoveFirst
        While Not (TblCons_L210.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If TblCons_L210("SaldoFinal") <> 0 Then
                Print #1, "|";
                Print #1, "L210"; "|";                                                                                                       '01-Tipo
                Print #1, TblCons_L210("Codigo"); "|";                                                                                       '02-Código da Conta Dinamica
                Print #1, TblCons_L210("Descricao"); "|";                                                                                    '03-Descrição
                Print #1, Trim(PFormat(Abs(TblCons_L210("SaldoFinal")), "9999999999#,##")); "|"                                              '04-Valor
                '********************************************************************************************************************
                RL = RL + 1
                RL210 = RL210 + 1
                R9999 = R9999 + 1
                AnalisaLinha
                '********************************************************************************************************************
            End If
            XTermometro.Value = XTermometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            TblCons_L210.MoveNext
        Wend
    End If
    Set TblCons_L210 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L300()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L300 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO L300 "
    LblMns.Caption = "REGISTRO L300": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContDemoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContDemoTmp AS" + Chr(13)
    SQL = SQL + "SELECT * FROM " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + " SELECT DISTINCT P.SpedEcf,P.Classificacao AS Classificacao,0 AS TotalDebito,0 AS TotalCredito" + Chr(13)
    SQL = SQL + " FROM ContLancamento L,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Debite = P.Redutor" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
   'SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
    SQL = SQL + " AND   P.Classificacao " + MSqlStrBt("300000000000-0", "699999999999-9") + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT DISTINCT P.SpedEcf,P.Classificacao AS Classificacao,0 AS TotalDebito,0 AS TotalCredito" + Chr(13)
    SQL = SQL + " FROM ContLancamento L,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
   'SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
    SQL = SQL + " AND   P.Classificacao " + MSqlStrBt("300000000000-0", "699999999999-9") + Chr(13)
    SQL = SQL + ") A " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_ContDemoTmp_Sped ON " + "T" + UsuarioCodigo + "_ContDemoTmp (SpedEcf) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_ContDemoTmp_Clas ON " + "T" + UsuarioCodigo + "_ContDemoTmp (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_ContDemoTmp" + Chr(13)
    SQL = SQL + " ORDER BY SpedEcf,Classificacao"
    '****************************************************************************************************************************
    Set TblCons_L300 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_L300.EOF) Then
        TblCons_L300.MoveFirst
        While Not (TblCons_L300.EOF)
            '********************************************************************************************************************
            SQL = " SELECT SUM(TotalDebito) AS TotalDebito,SUM(TotalCredito) AS TotalCredito" + Chr(13)
            SQL = SQL + " FROM" + Chr(13)
            SQL = SQL + " (" + Chr(13)
            SQL = SQL + "   SELECT SUM(Valor) AS TotalDebito,0 AS TotalCredito " + Chr(13)
            SQL = SQL + "   FROM  ContLancamento" + Chr(13)
            SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
            SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                               AND   Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
            SQL = SQL + "                               AND   Debite = " + MSqlStr(Mid(TblCons_L300("Classificacao"), 7)) + Chr(13)
            SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + "                              )" + Chr(13)
            SQL = SQL + "   UNION ALL" + Chr(13)
            SQL = SQL + "   SELECT  0 AS TotalDebito,SUM(Valor) AS TotalCredito " + Chr(13)
            SQL = SQL + "   FROM  ContLancamento" + Chr(13)
            SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
            SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                               AND   Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
            SQL = SQL + "                               AND   Credite = " + MSqlStr(Mid(TblCons_L300("Classificacao"), 7)) + Chr(13)
            SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + "                              )" + Chr(13)
            SQL = SQL + " ) A" + Chr(13)
            '********************************************************************************************************************
            Set TblCons_C300Tot = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_C300Tot.EOF) Then
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContDemoTmp SET" + Chr(13)
                SQL = SQL + " TotalDebito = " + MSqlNum(TblCons_C300Tot("TotalDebito")) + "," + Chr(13)
                SQL = SQL + " TotalCredito = " + MSqlNum(TblCons_C300Tot("TotalCredito")) + " " + Chr(13)
                SQL = SQL + " WHERE SpedEcf = " + MSqlStr(TblCons_L300("SpedEcf")) + " " + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_L300("Classificacao")) + " " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons_C300Tot = Nothing
            TblCons_L300.MoveNext
        Wend
    End If
    Set TblCons_L300 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SpedEcf,SUM(TotalCredito - TotalDebito) AS Total" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContDemoTmp" + Chr(13)
    SQL = SQL + " GROUP BY SpedEcf"
    SQL = SQL + " ORDER BY SpedEcf"
    '****************************************************************************************************************************
    Set TblCons_L300 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_L300.EOF) Then
        TblCons_L300.MoveFirst
        While Not (TblCons_L300.EOF)
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " *" + Chr(13)
            SQL = SQL + " FROM ContSpedEcfPlano" + Chr(13)
            SQL = SQL + " WHERE Classificacao =  " + MSqlStr(TblCons_L300("SpedEcf")) + Chr(13)
            SQL = SQL + " AND   Natureza =  " + MSqlStr("04")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                Print #1, "|";
                Print #1, "L300"; "|";                                                                                    '01-Tipo de Registro
                Print #1, TblCons_L300("SpedEcf"); "|";                                                                   '02-Código da Conta Referencial
                Print #1, TblCons("Descricao"); "|";                                                                      '03-Descrição
                Print #1, TblCons("Tipo"); "|";                                                                           '04-Tipo da Conta
                Print #1, TblCons("Nivel"); "|";                                                                          '05-Nivel
                Print #1, TblCons("Natureza"); "|";                                                                       '06-Natureza
                Print #1, TblCons("Superior"); "|";                                                                       '07-Superior
                Print #1, Trim(PFormat(Abs(TblCons_L300("Total")), "9999999999#,##")); "|";                               '08-VALOR FINAL
                Print #1, MDC(-TblCons_L300("Total")); "|"                                                                '09-D/C
            Else
                Print #1, "|";
                Print #1, "L300"; "|";                                                                                    '01-Tipo de Registro
                Print #1, MNull(TblCons_L300("SpedEcf")); "|";                                                            '02-Código da Conta Referencial
                Print #1, "NAO CADASTRADO"; "|";                                                                          '03-Descrição
                Print #1, "|";                                                                                            '04-Tipo da Conta
                Print #1, "|";                                                                                            '05-Nivel
                Print #1, "|";                                                                                            '06-Natureza
                Print #1, "|";                                                                                            '07-Superior
                Print #1, Trim(PFormat(Abs(Total), "9999999999#,##")); "|";                                               '08-VALOR FINAL
                Print #1, MDC(-TblCons_L300("Total")); "|"                                                                '09-D/C
            End If
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            RL = RL + 1
            RL300 = RL300 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_L300.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons_L300 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_L990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO L990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "L990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RL); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RL990 = RL990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_M001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M001 "
    LblMns.Caption = "REGISTRO M001": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM ContLalur L,ContLalurA A" + Chr(13)
    SQL = SQL + " WHERE L.Registro = A.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    QtdRegs = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M001"; "|";                                                                                                       '01-Tipo de Registro
    If QtdRegs <> 0 Then
        Print #1, "0"; "|"                                                                                                       '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    Else
        Print #1, "1"; "|"
    End If
    '****************************************************************************************************************************
    RM = RM + 1
    RM001 = RM001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M010()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M010 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M010 "
    LblMns.Caption = "REGISTRO M010": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
       DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
       DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    '********************************************* LALUR ************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Registro" + Chr(13)
    SQL = SQL + " FROM   ContLalur" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    Data IN (SELECT MIN(Data) FROM   ContLalur" + Chr(13)
    SQL = SQL + "                 WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 AND    TO_CHAR(Data,'MM/RRRR')=" + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    SQL = SQL + "                )" + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M010.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Set TblCons_M010 = Nothing
        Exit Sub
    End If
    Registro = TblCons_M010("Registro")
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SaldoInicial" + Chr(13)
    SQL = SQL + " FROM   ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE  (Redutor,Empresa)IN(" + Chr(13)
    SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
    SQL = SQL + "                             FROM   ContPlano C" + Chr(13)
    SQL = SQL + "                             WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                             AND    C.Lalurb='X'" + Chr(13)
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + " AND    MesAno=" + MSqlStr(Format(PFormat("01" + DtInicio, "##/##/##"), "MMYY")) + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    Anterior = MVal(TblCons_M010("SaldoInicial"))
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT  SUM(LucroLiquido)AS LucroLiquido FROM   ContLalur" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    Data " + MSqlDatBt(PFormat("01" + DtInicio, "##/##/####"), PFormat("3112" + Right(DtTermino, 2), "##/##/####")) + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    LucroLiquido = MVal(TblCons_M010("LucroLiquido"))
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    If LucroLiquido < 0 Then
        Print #1, "|";
        Print #1, "M010"; "|";                                                                                                                        '01-Tipo
        Print #1, "1.000"; "|";                                                                                                                       '02-Código Unívoco
        Print #1, "RESULTADO DO EXERCICIO"; "|";                                                                                                      '03-Descrição
        Print #1, Format(CDate(MDataPri(DtInicio)) - 1, "DDMMYYYY"); "|";                                                                             '04-Data Final do Período Anterior
        Print #1, "1.000"; "|";                                                                                                                       '05-Código Padrao Parte B A DO Elalur
        Print #1, "|";                                                                                                                                '06-Data Limite Para A Exclusão,Adição Ou Compensação
        Print #1, "I"; "|";                                                                                                                           '07-Indicador DO Tributo Da Adição/Exclusão
        Print #1, Trim(PFormat(Abs(Anterior), "9999999999#,##")); "|";                                                                                '08-Saldo Inicial
        Print #1, MDC(Anterior); "|";                                                                                                                 '09-D/C
        Print #1, "|"                                                                                                                                 '10-Cnpj No Caso De Situação Especial
        '************************************************************************************************************************
        RM = RM + 1
        RM010 = RM010 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* LACS *************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Registro" + Chr(13)
    SQL = SQL + " FROM   ContLacs" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    Data IN (SELECT MIN(Data) FROM   ContLacs" + Chr(13)
    SQL = SQL + "                 WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 AND    TO_CHAR(Data,'MM/RRRR')=" + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    SQL = SQL + "                )" + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M010.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Set TblCons_M010 = Nothing
        Exit Sub
    End If
    Registro = TblCons_M010("Registro")
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SaldoInicial" + Chr(13)
    SQL = SQL + " FROM   ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE  (Redutor,Empresa)IN(" + Chr(13)
    SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
    SQL = SQL + "                             FROM   ContPlano C" + Chr(13)
    SQL = SQL + "                             WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                             AND    C.Lalurb='X'" + Chr(13)
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + " AND    MesAno=" + MSqlStr(Format(PFormat("01" + DtInicio, "##/##/##"), "MMYY")) + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    Anterior = MVal(TblCons_M010("SaldoInicial"))
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT  SUM(LucroLiquido)AS LucroLiquido FROM   ContLacs" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    Data " + MSqlDatBt(PFormat("01" + DtInicio, "##/##/####"), PFormat("3112" + Right(DtTermino, 2), "##/##/####")) + Chr(13)
    Set TblCons_M010 = AbreTabela.SqlSELECT(SQL)
    LucroLiquido = MVal(TblCons_M010("LucroLiquido"))
    Set TblCons_M010 = Nothing
    '****************************************************************************************************************************
    If LucroLiquido < 0 Then
        Print #1, "|";
        Print #1, "M010"; "|";                                                                                                                        '01-Tipo
        Print #1, "1.003"; "|";                                                                                                                       '02-Código Unívoco
        Print #1, "RESULTADO DO EXERCICIO"; "|";                                                                                                      '03-Descrição
        Print #1, Format(CDate(MDataPri(DtInicio)) - 1, "DDMMYYYY"); "|";                                                                             '04-Data Final do Período Anterior
        Print #1, "1.003"; "|";                                                                                                                       '05-Código Padrao Parte B A DO ElACS
        Print #1, "|";                                                                                                                                '06-Data Limite Para A Exclusão,Adição Ou Compensação
        Print #1, "C"; "|";                                                                                                                           '07-Indicador DO Tributo Da Adição/Exclusão
        Print #1, Trim(PFormat(Abs(Anterior), "9999999999#,##")); "|";                                                                                '08-Saldo Inicial
        Print #1, MDC(Anterior); "|";                                                                                                                 '09-D/C
        Print #1, "|"                                                                                                                                 '10-Cnpj No Caso De Situação Especial
        '************************************************************************************************************************
        RM = RM + 1
        RM010 = RM010 + 1
        R9999 = R9999 + 1
        AnalisaLinha
        '************************************************************************************************************************
    End If
End Sub
Private Sub Registro_M030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M030 "
    LblMns.Caption = "REGISTRO M030": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M030 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M030.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M030("Registro")
    Set TblCons_M030 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
    Set TblCons_M030 = AbreTabela.SqlSELECT(SQL)
    Anterior = MVal(TblCons_M030("LucroAnterior"))
    Set TblCons_M030 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLalurCfg"
    Set TblCons_M030 = AbreTabela.SqlSELECT(SQL)
    IC = TblCons_M030("IC")
    Set TblCons_M030 = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M030"; "|";                                                                                                       '01-Tipo
    Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-Data do Início do Período
    Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|";                                                                      '03-Data do Fim do Período
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        Print #1, "A00"; "|"                                                                                                     '04- Período de apuração
    End If
    If OptPeriodo(1).Value = True Then
        Print #1, "T" + PFormat(AnoTriMes, "##"); "|"
    End If
    If OptPeriodo(2).Value = True Then
        Print #1, "A" + PFormat(AnoTriMes, "##"); "|"
    End If
    '****************************************************************************************************************************
    RM = RM + 1
    RM030 = RM030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M300()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M300 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M300 "
    LblMns.Caption = "REGISTRO M300": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M300 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M300.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M300("Registro")
    Set TblCons_M300 = Nothing
    '****************************************************************************************************************************
    Erase M300_Lalur
    Erase M300_Lalur_A
    Erase M300_Lalur_E
    '****************************************************************************************************************************
    SQL = "      SELECT *" + Chr(13)
    SQL = SQL + "  FROM (" + Chr(13)
    SQL = SQL + "        SELECT L.Registro," + Chr(13)
    SQL = SQL + "               Length(P.CtaDinamicaIR) AS Tamanho," + Chr(13)
    SQL = SQL + "               P.CtaDinamicaIR AS Codigo," + Chr(13)
    SQL = SQL + "               D.Descricao," + Chr(13)
    SQL = SQL + "               L.AE," + Chr(13)
    SQL = SQL + "               CASE" + Chr(13)
    SQL = SQL + "                 WHEN P.Lalur IS NOT NULL AND P.LalurB IS NOT NULL THEN" + Chr(13)
    SQL = SQL + "                   '1'" + Chr(13)
    SQL = SQL + "                 ELSE" + Chr(13)
    SQL = SQL + "                   '2'" + Chr(13)
    SQL = SQL + "               END AS Relacionamento," + Chr(13)
    SQL = SQL + "               SUM(L.Valor) AS Valor" + Chr(13)
    SQL = SQL + "          FROM ContLalurA L" + Chr(13)
    SQL = SQL + "         INNER JOIN ContPlano P" + Chr(13)
    SQL = SQL + "            ON L.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + "           AND P.Empresa = SUBSTR(L.Registro,1,2)"
    SQL = SQL + "         INNER JOIN ContSpedTabDinamicaIR D" + Chr(13)
    SQL = SQL + "            ON P.CtaDinamicaIR = D.Codigo" + Chr(13)
    SQL = SQL + "         WHERE L.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "         GROUP BY L.Registro," + Chr(13)
    SQL = SQL + "                  Length(P.CtaDinamicaIR)," + Chr(13)
    SQL = SQL + "                  P.CtaDinamicaIR," + Chr(13)
    SQL = SQL + "                  D.Descricao," + Chr(13)
    SQL = SQL + "                  L.AE," + Chr(13)
    SQL = SQL + "                  CASE" + Chr(13)
    SQL = SQL + "                    WHEN P.Lalur IS NOT NULL AND P.LalurB IS NOT NULL THEN" + Chr(13)
    SQL = SQL + "                      '1'" + Chr(13)
    SQL = SQL + "                    ELSE" + Chr(13)
    SQL = SQL + "                      '2'" + Chr(13)
    SQL = SQL + "                  END" + Chr(13)
    SQL = SQL + "         UNION ALL"
    SQL = SQL + "        SELECT C.Registro," + Chr(13)
    SQL = SQL + "               Length('2') AS Tamanho," + Chr(13)
    SQL = SQL + "               '2' AS Codigo," + Chr(13)
    SQL = SQL + "               'LUCRO LÍQUIDO ANTES DO IRPJ' AS Descricao," + Chr(13)
    SQL = SQL + "               'L' AS AE," + Chr(13)
    SQL = SQL + "               '' AS Relacionamento," + Chr(13)
    SQL = SQL + "               C.LucroLiquido" + Chr(13)
    SQL = SQL + "          FROM ContLalur C" + Chr(13)
    SQL = SQL + "          LEFT JOIN ContLalurA A" + Chr(13)
    SQL = SQL + "            ON C.Registro = A.Registro" + Chr(13)
    SQL = SQL + "         WHERE C.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " ORDER BY Tamanho, Codigo" + Chr(13)
    Set TblCons_M300 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M300.EOF) Then
        TblCons_M300.MoveFirst
        While Not (TblCons_M300.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M300"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M300("Codigo"); "|";                                                                                       '02-Código do Lançamento no e-Lalur
            Print #1, TblCons_M300("Descricao"); "|";                                                                                    '03-Descrição do Tipo de Lançamento no e-Lalur
            Print #1, TblCons_M300("AE"); "|";                                                                                           '04-Indicador do Tipo de Lançamento
            If TblCons_M300("Codigo") = "2" Then
                Print #1, "|";
            Else
                Print #1, TblCons_M300("Relacionamento"); "|";                                                                           '05-Indicador de Relacionamento do Lançamento da Parte A
            End If
            Print #1, Trim(PFormat(TblCons_M300("Valor"), "9999999999#,##")); "|";                                                       '06-Valor do Lançamento no e-Lalur
            Print #1, TblCons_M300("Descricao"); "|"                                                                                     '07-Histórico do Lançamento no e-Lalur
            '********************************************************************************************************************
            RM = RM + 1
            RM300 = RM300 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            For A = 0 To 99
                If M300_Lalur(A) = "" Then
                   M300_Lalur(A) = TblCons_M300("Registro")
                   If TblCons_M300("AE") = "A" Then M300_Lalur_A(A) = TblCons_M300("Valor")
                   If TblCons_M300("AE") = "E" Then M300_Lalur_E(A) = -TblCons_M300("Valor")
                   Exit For
                End If
            Next A
            '********************************************************************************************************************
            TblCons_M300.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons_M300 = Nothing
End Sub
Private Sub Registro_M305()
    Exit Sub  ' NÃO MANDAR POIS O RELACIONAMENTO DO M300 TEM QUE SER 1 OU 3  PRA IR
    '****************************************************************************************************************************
    '********************************************* REGISTRO M305 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M305 "
    LblMns.Caption = "REGISTRO M305": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M305 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M305.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M305("Registro")
    Set TblCons_M305 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT "
    SQL = SQL + " SUM(B.Debito) AS Debito," + Chr(13)
    SQL = SQL + " SUM(B.Credito) AS Credito" + Chr(13)
    SQL = SQL + " FROM   ContLalurB B" + Chr(13)
    SQL = SQL + " WHERE  B.Registro = " + MSqlStr(Registro)
    Set TblCons_M305 = AbreTabela.SqlSELECT(SQL)
    Saldo = MVal(TblCons_M305("Credito")) - MVal(TblCons_M305("Debito"))
    Set TblCons_M305 = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M305"; "|";                                                                                                       '01-Tipo
    Print #1, Registro; "|";                                                                                                     '02-Código Unívoco
    Print #1, Trim(PFormat(Abs(Saldo), "9999999999#,##")); "|";                                                                  '03-Valor Total dos Lançamentos
    Print #1, MDC(Saldo); "|"                                                                                                    '04-D/C
    '****************************************************************************************************************************
    RM = RM + 1
    RM305 = RM305 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M310()
    'Exit Sub  ' NÃO MANDAR POIS O RELACIONAMENTO DO M300 TEM QUE SER 2 OU 3  PRA IR
    '****************************************************************************************************************************
    '********************************************* REGISTRO M310 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M310 "
    LblMns.Caption = "REGISTRO M310": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M310 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M310.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M310("Registro")
    Set TblCons_M310 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT A.Classificacao," + Chr(13)
    SQL = SQL + " A.Valor," + Chr(13)
    SQL = SQL + " A.AE," + Chr(13)
    SQL = SQL + " DECODE(A.AE,'A','D','C') AS DC" + Chr(13)
    SQL = SQL + " FROM   ContLalurA A" + Chr(13)
    SQL = SQL + " WHERE  A.Registro = " + MSqlStr(Registro)
    SQL = SQL + "  AND   A.AE IN ('A', 'E')" + Chr(13)
    Set TblCons_M310 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M310.EOF) Then
        TblCons_M310.MoveFirst
        While Not (TblCons_M310.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M310"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M310("Classificacao"); "|";                                                                                '02-Código da Conta Contábil
            Print #1, "|";                                                                                                               '03-Código do Centro de Custos
            Print #1, Trim(PFormat(TblCons_M310("Valor"), "9999999999#,##")); "|";                                                       '04-Valor da Conta Utilizado no Lançamento da Parte A
            Print #1, TblCons_M310("DC"); "|"                                                                                            '05-D/C
            '********************************************************************************************************************
            RM = RM + 1
            RM310 = RM310 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            If TblCons_M310("DC") = "D" Then
                SQL = " SELECT L.Registro," + Chr(13)
                SQL = SQL + " L.Lote" + Chr(13)
                SQL = SQL + " FROM ContLancamento L," + Chr(13)
                SQL = SQL + " ContPlano P" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
                SQL = SQL + " AND   L.Debite = P.Redutor" + Chr(13)
                SQL = SQL + " AND   P.Grupo = " + MSqlStr(TblCons_M310("Classificacao")) + Chr(13)
            Else
                SQL = " SELECT L.Registro," + Chr(13)
                SQL = SQL + " L.Lote" + Chr(13)
                SQL = SQL + " FROM ContLancamento L," + Chr(13)
                SQL = SQL + " ContPlano P" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
                SQL = SQL + " AND   L.Credite = P.Redutor" + Chr(13)
                SQL = SQL + " AND   P.Grupo = " + MSqlStr(TblCons_M310("Classificacao")) + Chr(13)
            End If
            Set TblCons_M312 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_M312.EOF) Then
                TblCons_M312.MoveFirst
                While Not (TblCons_M312.EOF)
                    '***********************************************************************************************************
                    Print #1, "|";
                    Print #1, "M312"; "|";                                                                                               '01-Tipo
                    Print #1, TblCons_M312("Registro") + TblCons_M312("Lote"); "|"                                                       '02-Número do Lançamento Descrito na ECD (Escrituração Contábil Digital)
                    '***********************************************************************************************************
                    RM = RM + 1
                    RM312 = RM312 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '***********************************************************************************************************
                    TblCons_M312.MoveNext
                Wend
            End If
            TblCons_M310.MoveNext
        Wend
    End If
End Sub
Private Sub Registro_M315()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M315 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M315 "
    LblMns.Caption = "REGISTRO M315": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M315 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M315.EOF Then
        MsgBox "Não existe Lalur para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M315("Registro")
    Set TblCons_M315 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLalurProcesso" + Chr(13)
    SQL = SQL + " WHERE  Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND    AB = " + MSqlStr("A") + Chr(13)
    SQL = SQL + " ORDER BY Sequencia"
    Set TblCons_M315 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M315.EOF) Then
        TblCons_M315.MoveFirst
        While Not (TblCons_M315.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M315"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M315("Tipo"); "|";                                                                                         '02-Tipo do Processo
            Print #1, TblCons_M315("Processo"); "|"                                                                                      '03-Processo
            '********************************************************************************************************************
            RM = RM + 1
            RM315 = RM315 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons_M315.MoveNext
        Wend
    End If
End Sub
Private Sub Registro_M350()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M350 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M350 "
    LblMns.Caption = "REGISTRO M350": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M350 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M350.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M350("Registro")
    Set TblCons_M350 = Nothing
    '****************************************************************************************************************************
    Erase M350_Lacs
    Erase M350_Lacs_A
    Erase M350_Lacs_E
    '****************************************************************************************************************************
    SQL = "      SELECT *" + Chr(13)
    SQL = SQL + "  FROM (" + Chr(13)
    SQL = SQL + "        SELECT L.Registro," + Chr(13)
    SQL = SQL + "               Length(P.CtaDinamicaPJ) AS Tamanho," + Chr(13)
    SQL = SQL + "               P.CtaDinamicaPJ AS Codigo," + Chr(13)
    SQL = SQL + "               D.Descricao," + Chr(13)
    SQL = SQL + "               L.AE," + Chr(13)
    SQL = SQL + "               CASE" + Chr(13)
    SQL = SQL + "                 WHEN P.Lacs IS NOT NULL AND P.LacsB IS NOT NULL THEN" + Chr(13)
    SQL = SQL + "                    '1'" + Chr(13)
    SQL = SQL + "                 ELSE" + Chr(13)
    SQL = SQL + "                    '2'" + Chr(13)
    SQL = SQL + "               END AS Relacionamento," + Chr(13)
    SQL = SQL + "               SUM(L.Valor) AS Valor" + Chr(13)
    SQL = SQL + "          FROM ContLacsA L,ContPlano P,ContSpedTabDinamicaIR D" + Chr(13)
    SQL = SQL + "         WHERE L.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "           AND L.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + "           AND P.Empresa = SUBSTR(L.Registro,1,2)" + Chr(13)
    SQL = SQL + "           AND P.CtaDinamicaPJ = D.Codigo" + Chr(13)
    SQL = SQL + "         GROUP BY L.Registro," + Chr(13)
    SQL = SQL + "                  Length(P.CtaDinamicaPJ)," + Chr(13)
    SQL = SQL + "                  P.CtaDinamicaPJ," + Chr(13)
    SQL = SQL + "                  D.Descricao," + Chr(13)
    SQL = SQL + "                  L.AE," + Chr(13)
    SQL = SQL + "                  CASE" + Chr(13)
    SQL = SQL + "                    WHEN P.Lacs IS NOT NULL AND P.LacsB IS NOT NULL THEN" + Chr(13)
    SQL = SQL + "                       '1'" + Chr(13)
    SQL = SQL + "                    ELSE" + Chr(13)
    SQL = SQL + "                       '2'" + Chr(13)
    SQL = SQL + "                  END" + Chr(13)
    SQL = SQL + "         UNION ALL"
    SQL = SQL + "        SELECT C.Registro," + Chr(13)
    SQL = SQL + "               Length('2') AS Tamanho," + Chr(13)
    SQL = SQL + "               '2' AS Codigo," + Chr(13)
    SQL = SQL + "               'LUCRO ANTES DA CSLL' AS Descricao," + Chr(13)
    SQL = SQL + "               'L' AS AE," + Chr(13)
    SQL = SQL + "               '' AS Relacionamento," + Chr(13)
    SQL = SQL + "               C.LucroLiquido" + Chr(13)
    SQL = SQL + "          FROM ContLacs C" + Chr(13)
    SQL = SQL + "          LEFT JOIN ContLacsA A" + Chr(13)
    SQL = SQL + "            ON C.Registro = A.Registro" + Chr(13)
    SQL = SQL + "         WHERE C.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " ORDER BY Tamanho, Codigo" + Chr(13)
    Set TblCons_M350 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M350.EOF) Then
        TblCons_M350.MoveFirst
        While Not (TblCons_M350.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M350"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M350("Codigo"); "|";                                                                                       '02-Código do Lançamento no e-Lacs
            Print #1, TblCons_M350("Descricao"); "|";                                                                                    '03-Descrição do Tipo de Lançamento no e-Lacs
            Print #1, TblCons_M350("AE"); "|";                                                                                           '04-Indicador do Tipo de Lançamento
            If TblCons_M350("Codigo") = "2" Then
                Print #1, "|";
            Else
                Print #1, TblCons_M350("Relacionamento"); "|";                                                                           '05-Indicador de Relacionamento do Lançamento da Parte A
            End If
            Print #1, Trim(PFormat(TblCons_M350("Valor"), "9999999999#,##")); "|";                                                       '06-Valor do Lançamento no e-Lacs
            Print #1, TblCons_M350("Descricao"); "|"                                                                                     '07-Histórico do Lançamento no e-Lacs
            '********************************************************************************************************************
            RM = RM + 1
            RM350 = RM350 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            For A = 0 To 99
                If M350_Lacs(A) = "" Then
                   M350_Lacs(A) = TblCons_M350("Registro")
                   If TblCons_M350("AE") = "A" Then M350_Lacs_A(A) = TblCons_M350("Valor")
                   If TblCons_M350("AE") = "E" Then M350_Lacs_E(A) = -TblCons_M350("Valor")
                   Exit For
                End If
            Next A
            '********************************************************************************************************************
            TblCons_M350.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons_M350 = Nothing
End Sub
Private Sub Registro_M355()
    Exit Sub  ' NÃO MANDAR POIS O RELACIONAMENTO DO M300 TEM QUE SER 1 OU 3  PRA IR
    '****************************************************************************************************************************
    '********************************************* REGISTRO M355 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M355 "
    LblMns.Caption = "REGISTRO M355": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M355 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M355.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M355("Registro")
    Set TblCons_M355 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT "
    SQL = SQL + " SUM(B.Debito) AS Debito," + Chr(13)
    SQL = SQL + " SUM(B.Credito) AS Credito" + Chr(13)
    SQL = SQL + " FROM   ContLacsB B" + Chr(13)
    SQL = SQL + " WHERE  B.Registro = " + MSqlStr(Registro)
    Set TblCons_M355 = AbreTabela.SqlSELECT(SQL)
    Saldo = MVal(TblCons_M355("Credito")) - MVal(TblCons_M355("Debito"))
    Set TblCons_M355 = Nothing
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M355"; "|";                                                                                                       '01-Tipo
    Print #1, Registro; "|";                                                                                                     '02-Código Unívoco
    Print #1, Trim(PFormat(Abs(Saldo), "9999999999#,##")); "|";                                                                  '03-Valor Total dos Lançamentos
    Print #1, MDC(Saldo); "|"                                                                                                    '04-D/C
    '****************************************************************************************************************************
    RM = RM + 1
    RM355 = RM355 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M360()
    'Exit Sub  ' NÃO MANDAR POIS O RELACIONAMENTO DO M300 TEM QUE SER 2 OU 3  PRA IR
    'Exit Sub '  SOMENTE MANDAR O M360 SE RELACIONAMENTO DO M350 = 2 COMO MANDAMOS 1 OU 4 NÃO VAI
    '****************************************************************************************************************************
    '********************************************* REGISTRO M360 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M360 "
    LblMns.Caption = "REGISTRO M360": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M360 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M360.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M360("Registro")
    Set TblCons_M360 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT A.Classificacao," + Chr(13)
    SQL = SQL + " A.Valor," + Chr(13)
    SQL = SQL + " A.AE," + Chr(13)
    SQL = SQL + " DECODE(A.AE,'A','D','C') AS DC" + Chr(13)
    SQL = SQL + " FROM ContLacsA A" + Chr(13)
    SQL = SQL + "WHERE A.Registro = " + MSqlStr(Registro)
    SQL = SQL + "  AND A.AE IN ('A', 'E')" + Chr(13)
    Set TblCons_M360 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M360.EOF) Then
        TblCons_M360.MoveFirst
        While Not (TblCons_M360.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M360"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M360("Classificacao"); "|";                                                                                '02-Código da Conta Contábil
            Print #1, "|";                                                                                                               '03-Código do Centro de Custos
            Print #1, Trim(PFormat(TblCons_M360("Valor"), "9999999999#,##")); "|";                                                       '04-Valor da Conta Utilizado no Lançamento da Parte A
            Print #1, TblCons_M360("DC"); "|"                                                                                            '05-D/C
            '********************************************************************************************************************
            RM = RM + 1
            RM360 = RM360 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            If TblCons_M360("DC") = "D" Then
                SQL = " SELECT L.Registro," + Chr(13)
                SQL = SQL + " L.Lote" + Chr(13)
                SQL = SQL + " FROM ContLancamento L," + Chr(13)
                SQL = SQL + " ContPlano P" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
                SQL = SQL + " AND   L.Debite = P.Redutor" + Chr(13)
                SQL = SQL + " AND   P.Grupo = " + MSqlStr(TblCons_M360("Classificacao")) + Chr(13)
            Else
                SQL = " SELECT L.Registro," + Chr(13)
                SQL = SQL + " L.Lote" + Chr(13)
                SQL = SQL + " FROM ContLancamento L," + Chr(13)
                SQL = SQL + " ContPlano P" + Chr(13)
                SQL = SQL + " WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
                SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
                SQL = SQL + " AND   L.Credite = P.Redutor" + Chr(13)
                SQL = SQL + " AND   P.Grupo = " + MSqlStr(TblCons_M360("Classificacao")) + Chr(13)
            End If
            Set TblCons_M362 = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_M362.EOF) Then
                TblCons_M362.MoveFirst
                While Not (TblCons_M362.EOF)
                    '***********************************************************************************************************
                    Print #1, "|";
                    Print #1, "M362"; "|";                                                                                               '01-Tipo
                    Print #1, TblCons_M362("Registro") + TblCons_M362("Lote"); "|"                                                       '02-Número do Lançamento Descrito na ECD (Escrituração Contábil Digital)
                    '***********************************************************************************************************
                    RM = RM + 1
                    RM362 = RM362 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '***********************************************************************************************************
                    TblCons_M362.MoveNext
                Wend
            End If
            TblCons_M360.MoveNext
        Wend
    End If
End Sub
Private Sub Registro_M365()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M365 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M365 "
    LblMns.Caption = "REGISTRO M365": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M365 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M365.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M365("Registro")
    Set TblCons_M365 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLacsProcesso" + Chr(13)
    SQL = SQL + " WHERE  Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND    AB = " + MSqlStr("A") + Chr(13)
    SQL = SQL + " ORDER BY Sequencia"
    Set TblCons_M365 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M365.EOF) Then
        TblCons_M365.MoveFirst
        While Not (TblCons_M365.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M365"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M365("Tipo"); "|";                                                                                         '02-Tipo do Processo
            Print #1, TblCons_M365("Processo"); "|"                                                                                      '03-Processo
            '********************************************************************************************************************
            RM = RM + 1
            RM365 = RM365 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons_M365.MoveNext
        Wend
    End If
End Sub
Private Sub Registro_M410()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M410 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M410 "
    LblMns.Caption = "REGISTRO M410": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    'SQL = " SELECT" + Chr(13)
    'SQL = SQL + " L.Registro," + Chr(13)
    'SQL = SQL + " 'I' AS Tipo," + Chr(13)
    'SQL = SQL + " L.PreJuizoOper," + Chr(13)
    'SQL = SQL + " B.Credito-B.Debito AS Valor," + Chr(13)
    'SQL = SQL + " B.Historico," + Chr(13)
    'SQL = SQL + " 'N' AS Realizacao" + Chr(13)
    'SQL = SQL + " FROM ContLalur L,ContLalurB B" + Chr(13)
    'SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    'SQL = SQL + " AND   L. Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    'SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " L.Registro," + Chr(13)
    SQL = SQL + " 'I' AS Tipo," + Chr(13)
    SQL = SQL + " SUM(L.PreJuizoOper) AS PreJuizoOper," + Chr(13)
    SQL = SQL + " SUM(B.Credito-B.Debito) AS Valor," + Chr(13)
    SQL = SQL + " 'APURAÇÃO DE RESULTADO' AS Historico," + Chr(13)
    SQL = SQL + " 'N' AS Realizacao" + Chr(13)
    SQL = SQL + " FROM ContLalur L,ContLalurB B" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L. Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " GROUP BY L.Registro"
    Set TblCons_M410 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M410.EOF) Then
        TblCons_M410.MoveFirst
        While Not (TblCons_M410.EOF)
            '********************************************************************************************************************
            Valor = TblCons_M410("Valor")
            '********************************************************************************************************************
            For A = 0 To 99
                If TblCons_M410("Registro") = M300_Lalur(A) Then
                   Valor = Valor + M300_Lalur_A(A) + M300_Lalur_E(A)
                   Exit For
                End If
            Next A
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M410"; "|";                                                                                                       '01-Tipo
            Print #1, "1.000"; "|";                                                                                                      '02-Código da Conta do Lançamento
            Print #1, TblCons_M410("Tipo"); "|";                                                                                         '03-Código do Tributo
            Print #1, Trim(PFormat(Abs(Valor), "9999999999#,##")); "|";                                                                  '04-Valor
            Print #1, MDecode(MDC(Valor), "D", "PF", "CR"); "|";                                                                         '05-D/C
            Print #1, "|";                                                                                                               '06-Código Unívoco
            Print #1, TblCons_M410("Historico"); "|";                                                                                    '07-Historico
            Print #1, TblCons_M410("Realizacao"); "|"                                                                                    '08-Realização
            '*******************************************************************************************************************
            PreJuizoOper = TblCons_M410("PreJuizoOper")
            '*******************************************************************************************************************
            RM = RM + 1
            RM410 = RM410 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons_M410.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblCons_M410 = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'SQL = " SELECT" + Chr(13)
    'SQL = SQL + " L.Registro," + Chr(13)
    'SQL = SQL + " 'C' AS Tipo," + Chr(13)
    'SQL = SQL + " L.PreJuizoOper," + Chr(13)
    'SQL = SQL + " B.Credito-B.Debito AS Valor," + Chr(13)
    'SQL = SQL + " B.Historico," + Chr(13)
    'SQL = SQL + " 'N' AS Realizacao" + Chr(13)
    'SQL = SQL + " FROM ContLacs L,ContLacsB B" + Chr(13)
    'SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    'SQL = SQL + " AND   L. Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    'SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " L.Registro," + Chr(13)
    SQL = SQL + " 'C' AS Tipo," + Chr(13)
    SQL = SQL + " SUM(L.PreJuizoOper) AS PreJuizoOper," + Chr(13)
    SQL = SQL + " SUM(B.Credito-B.Debito) AS Valor," + Chr(13)
    SQL = SQL + " 'APURAÇÃO DE RESULTADO' AS Historico," + Chr(13)
    SQL = SQL + " 'N' AS Realizacao" + Chr(13)
    SQL = SQL + " FROM ContLacs L,ContLacsB B" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L. Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " GROUP BY L.Registro"
    Set TblCons_M410 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M410.EOF) Then
        TblCons_M410.MoveFirst
        While Not (TblCons_M410.EOF)
           '********************************************************************************************************************
            Valor = TblCons_M410("Valor")
            '********************************************************************************************************************
            For A = 0 To 99
                If TblCons_M410("Registro") = M350_Lacs(A) Then
                   Valor = Valor + M350_Lacs_A(A) + M350_Lacs_E(A)
                   Exit For
                End If
            Next A
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M410"; "|";                                                                                                       '01-Tipo
            Print #1, "1.003"; "|";                                                                                                      '02-Código da Conta do Lançamento
            Print #1, TblCons_M410("Tipo"); "|";                                                                                         '03-Código do Tributo
            Print #1, Trim(PFormat(Abs(Valor), "9999999999#,##")); "|";                                                                  '04-Valor
            Print #1, MDecode(MDC(Valor), "D", "BC", "CR"); "|";                                                                         '05-D/C
            Print #1, "|";                                                                                                               '06-Código Unívoco
            Print #1, TblCons_M410("Historico"); "|";                                                                                    '07-Historico
            Print #1, TblCons_M410("Realizacao"); "|"                                                                                    '08-Realização
            '********************************************************************************************************************
            PreJuizoOper = TblCons_M410("PreJuizoOper")
            '********************************************************************************************************************
            RM = RM + 1
            RM410 = RM410 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons_M410.MoveNext
        Wend
    End If
    '*******************************************************************************************************************
    Set TblCons_M410 = Nothing
    '****************************************************************************************************************************
'''    If DtTermino = TxtDataTermino Then
'''        Print #1, "|";
'''        Print #1, "M410"; "|";                                                                                                       '01-Tipo
'''        Print #1, Registro; "|";                                                                                                     '02-Código da Conta do Lançamento
'''        Print #1, "C"; "|";                                                                                                          '03-Código do Tributo
'''        Print #1, Trim(PFormat(Abs(PreJuizoOper), "9999999999#,##")); "|";                                                           '04-Valor
'''        Print #1, "BC"; "|";                                                                                                         '05-BC-BASE DE CALCULO NEGATIVA
'''        Print #1, "|";                                                                                                               '06-Código Unívoco
'''        Print #1, "BASE DE CÁLCULO NEGATIVA DA CSLL"; "|";                                                                           '07-Historico
'''        Print #1, "N"; "|"                                                                                                           '08-Realização
'''        '********************************************************************************************************************
'''        RM = RM + 1
'''        RM410 = RM410 + 1
'''        R9999 = R9999 + 1
'''        AnalisaLinha
'''    End If
End Sub
Private Sub Registro_M415()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M415 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M415 "
    LblMns.Caption = "REGISTRO M415": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M415 = AbreTabela.SqlSELECT(SQL)
    If TblCons_M415.EOF Then
        MsgBox "Não existe Lacs para o Mes : " + Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY"), vbExclamation, "Atenção"
        Exit Sub
    End If
    Registro = TblCons_M415("Registro")
    Set TblCons_M415 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContLalurProcesso" + Chr(13)
    SQL = SQL + " WHERE  Registro IN (SELECT MAX(Registro) AS Registro FROM ContLaLur WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + ")" + Chr(13)
    SQL = SQL + " AND    AB = " + MSqlStr("B") + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT * FROM ContLacsProcesso" + Chr(13)
    SQL = SQL + " WHERE  Registro IN (SELECT MAX(Registro) AS Registro FROM ContLacs WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + ")" + Chr(13)
    SQL = SQL + " AND    AB = " + MSqlStr("B") + Chr(13)
    Set TblCons_M415 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_M415.EOF) Then
        TblCons_M415.MoveFirst
        While Not (TblCons_M415.EOF)
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "M415"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_M415("Tipo"); "|";                                                                                         '02-Tipo do Processo
            Print #1, TblCons_M415("Processo"); "|"                                                                                      '03-Processo
            '********************************************************************************************************************
            RM = RM + 1
            RM415 = RM415 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '*******************************************************************************************************************
            TblCons_M415.MoveNext
        Wend
    End If
End Sub
Private Sub Registro_M500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M500 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M500 "
    LblMns.Caption = "REGISTRO M500": DoEvents
    '****************************************************************************************************************************
    IC = "I"
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat(AnoTriMes, "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    Registro = TblCons_M500("Registro")
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    'SQL = " SELECT SaldoInicial" + Chr(13)
    'SQL = SQL + " FROM   ContPlanoSaldo" + Chr(13)
    'SQL = SQL + " WHERE  (Redutor,Empresa)IN(" + Chr(13)
    'SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
    'SQL = SQL + "                             FROM   ContPlano C" + Chr(13)
    'SQL = SQL + "                             WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    'SQL = SQL + "                             AND    C.Lalurb='X'" + Chr(13)
    'SQL = SQL + ")" + Chr(13)
    'SQL = SQL + " AND    MesAno=" + MSqlStr(Format(PFormat("01" + DtInicio, "##/##/##"), "MMYY")) + Chr(13)
    SQL = " SELECT Anterior" + Chr(13)
    SQL = SQL + " FROM ContLalurB" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    Anterior = MVal(TblCons_M500("Anterior"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(B.Credito-B.Debito) AS Valor" + Chr(13)
    SQL = SQL + " FROM ContLalur L,ContLalurB B,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   B.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " AND   B.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   P.Lalur IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   P.LalurB IS NOT NULL" + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    ValorReflexoA = MVal(TblCons_M500("Valor"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(B.Credito-B.Debito) AS Valor" + Chr(13)
    SQL = SQL + " FROM ContLalur L,ContLalurB B,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   B.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " AND   B.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND  (( P.Lalur IS NULL" + Chr(13)
    SQL = SQL + "         AND   P.LalurB IS NOT NULL" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + "       OR" + Chr(13)
    SQL = SQL + "       P.Classificacao = '00000000000'" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    ValorSReflexoA = MVal(TblCons_M500("Valor"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    Dim M300 As Double
    '****************************************************************************************************************************
    M300 = 0
    For A = 0 To 99
        If M300_Lalur(A) <> "" Then
           M300 = M300 + M300_Lalur_A(A) + M300_Lalur_E(A)
        End If
    Next A
    '****************************************************************************************************************************
    M500_Lalur_Sdo = M500_Lalur_Sdo + M300
    '****************************************************************************************************************************
    ValorSReflexoA = ValorSReflexoA
    '****************************************************************************************************************************
    Atual = Anterior + ValorReflexoA + ValorSReflexoA
    '****************************************************************************************************************************
    If MVal(Registro) <> 0 Then
        Print #1, "|";
        Print #1, "M500"; "|";                                                                                                       '01-Tipo
        Print #1, "1.000"; "|";                                                                                                      '02-Código Unívoco
        Print #1, IC; "|";                                                                                                           '03-Código do Tributo
        Print #1, Trim(PFormat(Abs(Anterior), "9999999999#,##")); "|";                                                               '04-Saldo Inicial
        Print #1, MDC(Anterior); "|";                                                                                                '05-D/C
        Print #1, Trim(PFormat(Abs(ValorReflexoA), "9999999999#,##")); "|";                                                          '06-Com Reflexo na Parte A
        Print #1, MDC(ValorReflexoA); "|";                                                                                           '07-D/C
        Print #1, Trim(PFormat(Abs(ValorSReflexoA), "9999999999#,##")); "|";                                                         '08-Sem Reflexo na Parte A
        Print #1, MDC(ValorSReflexoA); "|";                                                                                          '09-D/C
        Print #1, Trim(PFormat(Abs(Atual), "9999999999#,##")); "|";                                                                  '10-Saldo Atual
        Print #1, MDC(Atual); "|"                                                                                                    '11-D/C
        '****************************************************************************************************************************
        RM = RM + 1
        RM500 = RM500 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    IC = "C"
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    Registro = TblCons_M500("Registro")
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    'SQL = " SELECT SaldoInicial" + Chr(13)
    'SQL = SQL + " FROM   ContPlanoSaldo" + Chr(13)
    'SQL = SQL + " WHERE  (Redutor,Empresa)IN(" + Chr(13)
    'SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
    'SQL = SQL + "                             FROM   ContPlano C" + Chr(13)
    'SQL = SQL + "                             WHERE  Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    'SQL = SQL + "                             AND    C.Lalurb='X'" + Chr(13)
    'SQL = SQL + ")" + Chr(13)
    'SQL = SQL + " AND    MesAno=" + MSqlStr(Format(PFormat("01" + DtInicio, "##/##/##"), "MMYY")) + Chr(13)
    SQL = " SELECT Anterior" + Chr(13)
    SQL = SQL + " FROM ContLacsB" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    Anterior = MVal(TblCons_M500("Anterior"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(B.Credito-B.Debito) AS Valor" + Chr(13)
    SQL = SQL + " FROM ContLacs L,ContLacsB B,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   B.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " AND   B.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   P.Lacs IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   P.LacsB IS NOT NULL" + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    ValorReflexoA = MVal(TblCons_M500("Valor"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(B.Credito-B.Debito) AS Valor" + Chr(13)
    SQL = SQL + " FROM ContLacs L,ContLacsB B,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Registro = B.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   B.Classificacao = P.Classificacao" + Chr(13)
    SQL = SQL + " AND   B.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND  (( P.Lacs IS NULL" + Chr(13)
    SQL = SQL + "         AND   P.LacsB IS NOT NULL" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + "       OR" + Chr(13)
    SQL = SQL + "       P.Classificacao = '00000000000'" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    Set TblCons_M500 = AbreTabela.SqlSELECT(SQL)
    ValorSReflexoA = MVal(TblCons_M500("Valor"))
    Set TblCons_M500 = Nothing
    '****************************************************************************************************************************
    Dim M350 As Double
    '****************************************************************************************************************************
    M350 = 0
    For A = 0 To 99
        If M350_Lacs(A) <> "" Then
           M350 = M350 + M350_Lacs_A(A) + M350_Lacs_E(A)
        End If
    Next A
    '****************************************************************************************************************************
    ValorSReflexoA = ValorSReflexoA
    '****************************************************************************************************************************
    M500_Lacs_Sdo = M500_Lacs_Sdo + M350
    '****************************************************************************************************************************
    Atual = Anterior + ValorReflexoA + ValorSReflexoA
    '****************************************************************************************************************************
    If MVal(Registro) <> 0 Then
        Print #1, "|";
        Print #1, "M500"; "|";                                                                                                       '01-Tipo
        Print #1, "1.003"; "|";                                                                                                      '02-Código Unívoco
        Print #1, IC; "|";                                                                                                           '03-Código do Tributo
        Print #1, Trim(PFormat(Abs(Anterior), "9999999999#,##")); "|";                                                               '04-Saldo Inicial
        Print #1, MDC(Anterior); "|";                                                                                                '05-D/C
        Print #1, Trim(PFormat(Abs(ValorReflexoA), "9999999999#,##")); "|";                                                          '06-Com Reflexo na Parte A
        Print #1, MDC(ValorReflexoA); "|";                                                                                           '07-D/C
        Print #1, Trim(PFormat(Abs(ValorSReflexoA), "9999999999#,##")); "|";                                                         '08-Sem Reflexo na Parte A
        Print #1, MDC(ValorSReflexoA); "|";                                                                                          '09-D/C
        Print #1, Trim(PFormat(Abs(Atual), "9999999999#,##")); "|";                                                                  '10-Saldo Atual
        Print #1, MDC(Atual); "|"                                                                                                    '11-D/C
        '****************************************************************************************************************************
        RM = RM + 1
        RM500 = RM500 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '***************************************************************************************************************************************************************************************
End Sub
Private Sub Registro_M990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "M990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RM); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RM990 = RM990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_N001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO N001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N001 "
    LblMns.Caption = "REGISTRO N001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "N001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RN = RN + 1
    RN001 = RN001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_N030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO N030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N030 "
    LblMns.Caption = "REGISTRO N030": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If CDate(MDataPri(DtInicio)) < CDate(TxtDataAbertura) Then DtInicio = TxtDataAbertura
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "N030"; "|";                                                                                                       '01-Tipo
    Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                       '02-Data do Início do Período
    Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|";                                                                      '03-Data do Fim do Período
    If OptPeriodo(0).Value = True Then
        Print #1, "A00"; "|"                                                                                                     '04-Período de Apuração
    End If
    If OptPeriodo(1).Value = True Then
        Print #1, "T" + PFormat(AnoTriMes, "##"); "|"
    End If
    If OptPeriodo(2).Value = True Then
        Print #1, "A" + PFormat(AnoTriMes, "##"); "|"
    End If
    '****************************************************************************************************************************
    RN = RN + 1
    RN030 = RN030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
End Sub
Private Sub Registro_N500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO N500 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N500 "
    LblMns.Caption = "REGISTRO N500": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT P.Registro,I.Codigo,D.Descricao,I.Valor" + Chr(13)
    SQL = SQL + " FROM  ContSpedEcfN500 P,ContSpedEcfN500Item I,ContSpedTabDinamicaN500 D" + Chr(13)
    SQL = SQL + " WHERE P.Registro=I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " ORDER BY I.Codigo" + Chr(13)
    Set TblCons_N500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N500.EOF) Then
       TblCons_N500.MoveFirst
       While Not (TblCons_N500.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N500"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N500("Codigo"); "|";                                                                                '02-Código Unívoco
            Print #1, TblCons_N500("Descricao"); "|";                                                                             '03-Descrição
            Print #1, Trim(PFormat(TblCons_N500("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN500 = RN500 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N500.MoveNext
       Wend
    End If
    Set TblCons_N500 = Nothing
End Sub
Private Sub Registro_N620()
    If OptPeriodo(2).Value = False Then Exit Sub  ' SÓ VAI MENSAL
    '****************************************************************************************************************************
    '********************************************* REGISTRO N620 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N620 "
    LblMns.Caption = "REGISTRO N620": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT I.Codigo,D.Descricao,I.Valor" + Chr(13)
    SQL = SQL + " FROM  ContSpedEcfN620 P,ContSpedEcfN620Item I,ContSpedTabDinamicaN620 D" + Chr(13)
    SQL = SQL + " WHERE P.Registro=I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " ORDER BY I.Codigo" + Chr(13)
    Set TblCons_N620 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N620.EOF) Then
       TblCons_N620.MoveFirst
       While Not (TblCons_N620.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N620"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N620("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_N620("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_N620("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN620 = RN620 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N620.MoveNext
       Wend
    End If
    Set TblCons_N620 = Nothing
End Sub
Private Sub Registro_N630()
    If OptPeriodo(2).Value = True Then Exit Sub  ' NÃO VAI MENSALl
    '****************************************************************************************************************************
    '********************************************* REGISTRO N630 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N630 "
    LblMns.Caption = "REGISTRO N630": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLalur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_N630 = AbreTabela.SqlSELECT(SQL)
    Registro = TblCons_N630("Registro")
    Set TblCons_N630 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT I.Codigo," + Chr(13)
    SQL = SQL + " D.Descricao," + Chr(13)
    SQL = SQL + " I.Valor" + Chr(13)
    SQL = SQL + " FROM ContLalurIr I,ContSpedTabDinamicaLalurIr D" + Chr(13)
    SQL = SQL + " WHERE I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Codigo  <> " + MSqlStr("0") + Chr(13)
    SQL = SQL + " ORDER BY  I.Codigo"
    Set TblCons_N630 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N630.EOF) Then
       TblCons_N630.MoveFirst
       While Not (TblCons_N630.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N630"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N630("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_N630("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_N630("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN630 = RN630 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N630.MoveNext
       Wend
    End If
    Set TblCons_N630 = Nothing
End Sub
Private Sub Registro_N650()
    '****************************************************************************************************************************
    '********************************************* REGISTRO N650 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N650 "
    LblMns.Caption = "REGISTRO N650": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM ContLacs" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   TO_CHAR(Data,'MM/RRRR') = " + MSqlStr(Format(PFormat("01" + DtTermino, "##/##/##"), "MM/YYYY")) + Chr(13)
    Set TblCons_N650 = AbreTabela.SqlSELECT(SQL)
    Registro = TblCons_N650("Registro")
    Set TblCons_N650 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT I.Codigo," + Chr(13)
    SQL = SQL + " D.Descricao," + Chr(13)
    SQL = SQL + " I.Valor" + Chr(13)
    SQL = SQL + " FROM ContLacsIr I,ContSpedTabDinamicaLacsIr D" + Chr(13)
    SQL = SQL + " WHERE I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   I.Registro  = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   I.Codigo  <> " + MSqlStr("0") + Chr(13)
    SQL = SQL + " ORDER BY  I.Codigo"
    Set TblCons_N650 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N650.EOF) Then
       TblCons_N650.MoveFirst
       While Not (TblCons_N650.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N650"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N650("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_N650("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_N650("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN650 = RN650 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N650.MoveNext
       Wend
    End If
    Set TblCons_N650 = Nothing
End Sub
Private Sub Registro_N660()
    If OptPeriodo(2).Value = False Then Exit Sub  ' SÓ VAI MENSAL
    '****************************************************************************************************************************
    '********************************************* REGISTRO N660 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N660 "
    LblMns.Caption = "REGISTRO N660": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT I.Codigo,D.Descricao,I.Valor" + Chr(13)
    SQL = SQL + " FROM  ContSpedEcfN660 P,ContSpedEcfN660Item I,ContSpedTabDinamicaN660 D" + Chr(13)
    SQL = SQL + " WHERE P.Registro=I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " ORDER BY I.Codigo" + Chr(13)
    Set TblCons_N660 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N660.EOF) Then
       TblCons_N660.MoveFirst
       While Not (TblCons_N660.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N660"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N660("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_N660("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_N660("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN660 = RN660 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N660.MoveNext
       Wend
    End If
    Set TblCons_N660 = Nothing
End Sub
Private Sub Registro_N670()
    If OptPeriodo(2).Value = True Then Exit Sub  ' NÃO VAI MENSAL
    '****************************************************************************************************************************
    '********************************************* REGISTRO N670 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO N670 "
    LblMns.Caption = "REGISTRO N670": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT I.Codigo,D.Descricao,I.Valor" + Chr(13)
    SQL = SQL + " FROM  ContSpedEcfN670 P,ContSpedEcfN670Item I,ContSpedTabDinamicaN670 D" + Chr(13)
    SQL = SQL + " WHERE P.Registro=I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " ORDER BY I.Codigo" + Chr(13)
    Set TblCons_N670 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_N670.EOF) Then
       TblCons_N670.MoveFirst
       While Not (TblCons_N670.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "N670"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_N670("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_N670("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_N670("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RN = RN + 1
            RN670 = RN670 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_N670.MoveNext
       Wend
    End If
    Set TblCons_N670 = Nothing
End Sub
Private Sub Registro_N990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO N990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "N990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RN); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RN990 = RN990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_P001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P001 "
    LblMns.Caption = "REGISTRO P001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "P001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RP = RP + 1
    RP001 = RP001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_P030()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P030 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P030 "
    LblMns.Caption = "REGISTRO P030": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    If MDataInv(DtInicio) < MDataInv(Format(TxtDataAbertura, "MMYY")) Then Exit Sub
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "P030"; "|";                                                                                                       '01-Tipo
    If CDate(MDataPri(DtInicio)) > CDate(TxtDataAbertura) Then
        Print #1, Format(MDataPri(DtInicio), "DDMMYYYY"); "|";                                                                   '02-Data do Início do Período
    Else
        Print #1, Format(TxtDataAbertura, "DDMMYYYY"); "|";
    End If
    Print #1, Format(MDataUlt(DtTermino), "DDMMYYYY"); "|";                                                                      '03-Data do Fim do Período
    If AnoTriMes = 1 Then Print #1, "T01"; "|"
    If AnoTriMes = 2 Then Print #1, "T02"; "|"
    If AnoTriMes = 3 Then Print #1, "T03"; "|"
    If AnoTriMes = 4 Then Print #1, "T04"; "|"
    '****************************************************************************************************************************
    RP = RP + 1
    RP030 = RP030 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
End Sub
Private Sub Registro_P100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P100 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P100 "
    LblMns.Caption = "REGISTRO P100": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " V.SpedEcf," + Chr(13)
    SQL = SQL + "  Sum(V.SaldoInicial) AS SaldoInicial," + Chr(13)
    SQL = SQL + "  Sum(V.Debito) AS Debito," + Chr(13)
    SQL = SQL + "  Sum(V.Credito) AS Credito," + Chr(13)
    SQL = SQL + "  Sum(V.SaldoFinal) AS SaldoFinal," + Chr(13)
    SQL = SQL + " S.Classificacao," + Chr(13)
    SQL = SQL + " S.Descricao," + Chr(13)
    SQL = SQL + " S.Ordem," + Chr(13)
    SQL = SQL + " S.Tipo," + Chr(13)
    SQL = SQL + " S.Superior," + Chr(13)
    SQL = SQL + " S.Nivel," + Chr(13)
    SQL = SQL + " S.Natureza" + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       P.SpedEcf," + Chr(13)
    SQL = SQL + "       NVL((SELECT NVL(S.SaldoInicial,0)" + Chr(13)
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    S.MesAno = " + MSqlStr(DtInicio) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoInicial," + Chr(13)
    '************************************************************************************************************
    SQL = SQL + "       NVL((SELECT SUM(NVL(S.Debito,0))"
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    SUBSTR(S.MesAno,3,2)||SUBSTR(S.MesAno,1,2) " + MSqlStrBt(MDataInv(DtInicio), MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "            ),0) AS Debito," + Chr(13)
    '************************************************************************************************************
    SQL = SQL + "       NVL((SELECT SUM(NVL(S.Credito,0))"
    SQL = SQL + "            FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "            WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "            AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "            AND    SUBSTR(S.MesAno,3,2)||SUBSTR(S.MesAno,1,2) " + MSqlStrBt(MDataInv(DtInicio), MDataInv(DtTermino)) + Chr(13)
    SQL = SQL + "            ),0) AS Credito," + Chr(13)
    '************************************************************************************************************
    SQL = SQL + "        NVL((SELECT NVL(S.SaldoFinal,0)" + Chr(13)
    SQL = SQL + "             FROM   ContPlanoSaldo S" + Chr(13)
    SQL = SQL + "             WHERE  P.Empresa = S.Empresa" + Chr(13)
    SQL = SQL + "             AND    P.Classificacao = S.Classificacao" + Chr(13)
    SQL = SQL + "             AND    S.MesAno = " + MSqlStr(DtTermino) + Chr(13)
    SQL = SQL + "            ),0) AS SaldoFinal" + Chr(13)
    SQL = SQL + "        FROM ContPlano P" + Chr(13)
    SQL = SQL + "        WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND   P.Redutor <> '00000-0'" + Chr(13)
    SQL = SQL + "        AND   P.GrupoGeral IN ('1','2')" + Chr(13)
    SQL = SQL + "      ) V," + Chr(13)
    SQL = SQL + "      ContSpedEcfPlano S" + Chr(13)
    SQL = SQL + " WHERE V.SpedEcf = S.Classificacao" + Chr(13)
    SQL = SQL + " AND   (SaldoInicial <> 0" + Chr(13)
    SQL = SQL + "        OR" + Chr(13)
    SQL = SQL + "        SaldoFinal <> 0" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + "  GROUP BY" + Chr(13)
    SQL = SQL + "           V.SpedEcf," + Chr(13)
    SQL = SQL + "           S.Classificacao," + Chr(13)
    SQL = SQL + "           S.Descricao," + Chr(13)
    SQL = SQL + "           S.Ordem," + Chr(13)
    SQL = SQL + "           S.Tipo," + Chr(13)
    SQL = SQL + "           S.Superior," + Chr(13)
    SQL = SQL + "           S.Nivel," + Chr(13)
    SQL = SQL + "           S.Natureza" + Chr(13)
    SQL = SQL + "  ORDER BY Classificacao" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_P100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P100.EOF) Then
        TblCons_P100.MoveFirst
        While Not (TblCons_P100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "P100"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_P100("SpedEcf"); "|";                                                                                      '02-Código da Conta Referencial
            Print #1, Replace(TblCons_P100("Descricao"), Chr(191), Chr(150)); "|";                                                       '03-Descrição
            Print #1, TblCons_P100("Tipo"); "|";                                                                                         '04-Tipo de Conta
            Print #1, TblCons_P100("Nivel"); "|";                                                                                        '05-Nível da Conta
            Print #1, TblCons_P100("Natureza"); "|";                                                                                     '06-Natureza da Conta
            Print #1, TblCons_P100("Superior"); "|";                                                                                     '07-Código conta superior
            Print #1, Trim(PFormat(Abs(TblCons_P100("SaldoInicial")), "9999999999#,##")); "|";                                           '08-Valor do Saldo Inicial
            Print #1, MDC(TblCons_P100("SaldoInicial")); "|";                                                                            '09-Situação do Saldo Inicial
            Print #1, Trim(PFormat(Abs(TblCons_P100("Debito")), "9999999999#,##")); "|";                                                 '10-Valor do Debito
            Print #1, Trim(PFormat(Abs(TblCons_P100("Credito")), "9999999999#,##")); "|";                                                '11-Valor do Credito
            Print #1, Trim(PFormat(Abs(TblCons_P100("SaldoFinal")), "9999999999#,##")); "|";                                             '12-Valor do Saldo Final
            Print #1, MDC(TblCons_P100("SaldoFinal")); "|"                                                                               '13-Situação do Saldo Final
            '********************************************************************************************************************
            RP = RP + 1
            RP100 = RP100 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_P100.MoveNext
        Wend
    End If
    Set TblCons_P100 = Nothing
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_P150()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P150 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P150 "
    LblMns.Caption = "REGISTRO P150": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Data) AS Data " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + " AND   Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " GROUP BY Data" + Chr(13)
    SQL = SQL + " ORDER BY Data"
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_P150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P150.EOF) Then
        TblCons_P150.MoveFirst
        While Not (TblCons_P150.EOF)
            '********************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContDemoTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContDemoTmp AS" + Chr(13)
            SQL = SQL + "SELECT * FROM " + Chr(13)
            SQL = SQL + "(" + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.SpedEcf,P.Classificacao AS Classificacao,0 AS TotalDebito,0 AS TotalCredito" + Chr(13)
            SQL = SQL + " FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Debite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_P150("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + " UNION " + Chr(13)
            SQL = SQL + " SELECT DISTINCT P.SpedEcf,P.Classificacao AS Classificacao,0 AS TotalDebito,0 AS TotalCredito" + Chr(13)
            SQL = SQL + " FROM ContLancamento L,ContPlano P" + Chr(13)
            SQL = SQL + " WHERE L.Credite = P.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Empresa = P.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data = " + MSqlDat(TblCons_P150("Data")) + Chr(13)
            SQL = SQL + " AND   L.Lote = " + MSqlStr("999999") + Chr(13)
            SQL = SQL + " AND   P.Classificacao > " + MSqlStr("299999999999-9") + Chr(13)
            SQL = SQL + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE INDEX Ix_ContDemoTmp_Sped ON " + "T" + UsuarioCodigo + "_ContDemoTmp (SpedEcf) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE INDEX Ix_ContDemoTmp_Clas ON " + "T" + UsuarioCodigo + "_ContDemoTmp (Classificacao) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_ContDemoTmp" + Chr(13)
            SQL = SQL + " ORDER BY SpedEcf,Classificacao"
            '********************************************************************************************************************
            Set TblCons_P150Tmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_P150Tmp.EOF) Then
                TblCons_P150Tmp.MoveFirst
                While Not (TblCons_P150Tmp.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT SUM(TotalDebito) AS TotalDebito,SUM(TotalCredito) AS TotalCredito" + Chr(13)
                    SQL = SQL + " FROM" + Chr(13)
                    SQL = SQL + " (" + Chr(13)
                    SQL = SQL + "   SELECT SUM(Valor) AS TotalDebito,0 AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_P150("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Debite = " + MSqlStr(Mid(TblCons_P150Tmp("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + "   UNION ALL" + Chr(13)
                    SQL = SQL + "   SELECT  0 AS TotalDebito,SUM(Valor) AS TotalCredito " + Chr(13)
                    SQL = SQL + "   FROM  ContLancamento" + Chr(13)
                    SQL = SQL + "   WHERE (Empresa,Registro) IN(" + Chr(13)
                    SQL = SQL + "                               SELECT Empresa,Registro FROM ContLancamento" + Chr(13)
                    SQL = SQL + "                               WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "                               AND   Data = " + MSqlDat(TblCons_P150("Data")) + Chr(13)
                    SQL = SQL + "                               AND   Credite = " + MSqlStr(Mid(TblCons_P150Tmp("Classificacao"), 7)) + Chr(13)
                    SQL = SQL + "                               AND   Lote = " + MSqlStr("999999") + Chr(13)
                    SQL = SQL + "                              )" + Chr(13)
                    SQL = SQL + " )" + Chr(13)
                    '************************************************************************************************************
                    Set TblCons_C300Tot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons_C300Tot.EOF) Then
                        SQL = " UPDATE " + "T" + UsuarioCodigo + "_ContDemoTmp SET" + Chr(13)
                        SQL = SQL + " TotalDebito = " + MSqlNum(TblCons_C300Tot("TotalDebito")) + "," + Chr(13)
                        SQL = SQL + " TotalCredito = " + MSqlNum(TblCons_C300Tot("TotalCredito")) + " " + Chr(13)
                        SQL = SQL + " WHERE SpedEcf = " + MSqlStr(TblCons_P150Tmp("SpedEcf")) + " " + Chr(13)
                        SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons_P150Tmp("Classificacao")) + " " + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblCons_C300Tot = Nothing
                    TblCons_P150Tmp.MoveNext
                Wend
            End If
            Set TblCons_P150Tmp = Nothing
            '********************************************************************************************************************
            SQL = " SELECT SpedEcf,SUM(TotalCredito - TotalDebito) AS Total" + Chr(13)
            SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContDemoTmp" + Chr(13)
            SQL = SQL + " GROUP BY SpedEcf"
            SQL = SQL + " ORDER BY SpedEcf"
            '********************************************************************************************************************
            Set TblCons_P150Tmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons_P150Tmp.EOF) Then
                TblCons_P150Tmp.MoveFirst
                While Not (TblCons_P150Tmp.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " *" + Chr(13)
                    SQL = SQL + " FROM ContSpedEcfPlano" + Chr(13)
                    SQL = SQL + " WHERE Classificacao =  " + MSqlStr(TblCons_P150Tmp("SpedEcf")) + Chr(13)
                    SQL = SQL + " AND   Natureza =  " + MSqlStr("04")
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    '************************************************************************************************************
                    If Not (TblCons.EOF) Then
                        Print #1, "|";
                        Print #1, "P150"; "|";                                                                                    '01-Tipo de Registro
                        Print #1, TblCons_P150Tmp("SpedEcf"); "|";                                                                '02-Código da Conta Referencial
                        Print #1, TblCons("Descricao"); "|";                                                                      '03-Descrição
                        Print #1, TblCons("Tipo"); "|";                                                                           '04-Tipo da Conta
                        Print #1, TblCons("Nivel"); "|";                                                                          '05-Nivel
                        Print #1, TblCons("Natureza"); "|";                                                                       '06-Natureza
                        Print #1, TblCons("Superior"); "|";                                                                       '07-Superior
                        Print #1, Trim(PFormat(Abs(TblCons_P150Tmp("Total")), "9999999999#,##")); "|";                            '08-VALOR FINAL
                        Print #1, MDC(-TblCons_P150Tmp("Total")); "|"                                                             '09-D/C
                    Else
                        Print #1, "|";
                        Print #1, "P150"; "|";                                                                                    '01-Tipo de Registro
                        Print #1, MNull(TblCons_P150Tmp("SpedEcf")); "|";                                                         '02-Código da Conta Referencial
                        Print #1, "NAO CADASTRADO"; "|";                                                                          '03-Descrição
                        Print #1, "|";                                                                                            '04-Tipo da Conta
                        Print #1, "|";                                                                                            '05-Nivel
                        Print #1, "|";                                                                                            '06-Natureza
                        Print #1, "|";                                                                                            '07-Superior
                        Print #1, Trim(PFormat(Abs(Total), "9999999999#,##")); "|";                                               '08-VALOR FINAL
                        Print #1, MDC(-TblCons_P150Tmp("Total")); "|"                                                             '09-D/C
                    End If
                    '************************************************************************************************************
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    RP = RP + 1
                    RP150 = RP150 + 1
                    R9999 = R9999 + 1
                    AnalisaLinha
                    '************************************************************************************************************
                    TblCons_P150Tmp.MoveNext
                    '************************************************************************************************************
                Wend
            End If
            Set TblCons_P150Tmp = Nothing
            TblCons_P150.MoveNext
        Wend
    End If
    Set TblCons_P150 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    XTermometro.Value = XTermometro.Value + 80
    '****************************************************************************************************************************
End Sub
Private Sub Registro_P200()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P200 "
    LblMns.Caption = "REGISTRO P200": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SUM(Credite)-Sum(Debite) AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       L.Valor AS Debite," + Chr(13)
    SQL = SQL + "       0 AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPres D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPRes = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       0 AS Debite," + Chr(13)
    SQL = SQL + "       L.Valor AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPres D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPRes = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo," + Chr(13)
    SQL = SQL + "          Descricao" + Chr(13)
    SQL = SQL + " ORDER BY Codigo" + Chr(13)
    Set TblCons_P200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P200.EOF) Then
       TblCons_P200.MoveFirst
       While Not (TblCons_P200.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "P200"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_P200("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_P200("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_P200("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RP = RP + 1
            RP200 = RP200 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_P200.MoveNext
       Wend
    End If
    Set TblCons_P200 = Nothing
End Sub
Private Sub Registro_P300()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P300 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P300 "
    LblMns.Caption = "REGISTRO P300": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SUM(Credite)-Sum(Debite) AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       L.Valor AS Debite," + Chr(13)
    SQL = SQL + "       0 AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrIr D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrIr = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       0 AS Debite," + Chr(13)
    SQL = SQL + "       L.Valor AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrIr D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrIr = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo," + Chr(13)
    SQL = SQL + "          Descricao" + Chr(13)
    SQL = SQL + " ORDER BY Codigo" + Chr(13)
    Set TblCons_P300 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P300.EOF) Then
       TblCons_P300.MoveFirst
       While Not (TblCons_P300.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "P300"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_P300("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_P300("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_P300("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RP = RP + 1
            RP300 = RP300 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_P300.MoveNext
       Wend
    End If
    Set TblCons_P300 = Nothing
End Sub
Private Sub Registro_P400()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P400 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P400 "
    LblMns.Caption = "REGISTRO P400": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SUM(Credite)-Sum(Debite) AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       L.Valor AS Debite," + Chr(13)
    SQL = SQL + "       0 AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrCs D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrCs = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       0 AS Debite," + Chr(13)
    SQL = SQL + "       L.Valor AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrCs D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrCs = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo," + Chr(13)
    SQL = SQL + "          Descricao" + Chr(13)
    SQL = SQL + " ORDER BY Codigo" + Chr(13)
    Set TblCons_P400 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P400.EOF) Then
       TblCons_P400.MoveFirst
       While Not (TblCons_P400.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "P400"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_P400("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_P400("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_P400("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RP = RP + 1
            RP400 = RP400 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_P400.MoveNext
       Wend
    End If
    Set TblCons_P400 = Nothing
End Sub
Private Sub Registro_P500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P500 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO P500 "
    LblMns.Caption = "REGISTRO P500": DoEvents
    '****************************************************************************************************************************
    If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
    If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
    If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
    If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " SUM(Credite)-Sum(Debite) AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       L.Valor AS Debite," + Chr(13)
    SQL = SQL + "       0 AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrCsll D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrCsll = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Debite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       D.Codigo," + Chr(13)
    SQL = SQL + "       D.Descricao," + Chr(13)
    SQL = SQL + "       0 AS Debite," + Chr(13)
    SQL = SQL + "       L.Valor AS Credite" + Chr(13)
    SQL = SQL + "       FROM ContPlano P,ContSpedTabDinamicaPrCsll D,ContLancamento L" + Chr(13)
    SQL = SQL + "       WHERE P.CtaDinamicaPrCsll = D.Codigo" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + "       AND   P.Redutor = L.Credite" + Chr(13)
    SQL = SQL + "       AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(DtInicio), MDataUlt(DtTermino)) + Chr(13)
    SQL = SQL + "       AND   L.Lote <>'999999'" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo," + Chr(13)
    SQL = SQL + "          Descricao" + Chr(13)
    SQL = SQL + " ORDER BY Codigo" + Chr(13)
    Set TblCons_P500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_P500.EOF) Then
       TblCons_P500.MoveFirst
       While Not (TblCons_P500.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "P500"; "|";                                                                                                '01-Tipo
            Print #1, TblCons_P500("Codigo"); "|";                                                                                '02-Código
            Print #1, TblCons_P500("Descricao"); "|";                                                                             '03-Descricao
            Print #1, Trim(PFormat(TblCons_P500("Valor"), "9999999999#,##")); "|"                                                 '04-Valor
            '****************************************************************************************************************************
            RP = RP + 1
            RP500 = RP500 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_P500.MoveNext
       Wend
    End If
    Set TblCons_P500 = Nothing
End Sub
Private Sub Registro_P990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO P990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "P990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RP); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RP990 = RP990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_X001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO X001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO X001 "
    LblMns.Caption = "REGISTRO X001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "X001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "1"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RX = RX + 1
    RX001 = RX001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_X990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO X990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "X990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RX); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RX990 = RX990 + 1
    R9999 = R9999 + 1
    AnalisaLinha
End Sub
Private Sub Registro_Y001()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y001 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y001 "
    LblMns.Caption = "REGISTRO Y001": DoEvents
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "Y001"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, "0"; "|"                                                                                                           '02-Indicador de Movimento - 0-Com dados 1-Sem dados
    '****************************************************************************************************************************
    RY = RY + 1
    RY001 = RY001 + 1
    R9999 = R9999 + 1
    AnalisaLinha
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_Y540()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y540 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y540 "
    LblMns.Caption = "REGISTRO Y540": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfCnae" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Ano = " + MSqlStr(Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + " ORDER BY  Cnae"
    Set TblCons_Y540 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y540.EOF) Then
       TblCons_Y540.MoveFirst
       While Not (TblCons_Y540.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "Y540"; "|";                                                                                                '01-Tipo
            Print #1, PFormat(TblConsEmpresa("Cnpj"), "{##############}"); "|";                                                   '02-CNPJCPF
            Print #1, Trim(PFormat(TblCons_Y540("CnaeFat"), "9999999999#,##")); "|";                                              '03-Valor
            Print #1, TblCons_Y540("Cnae"); "|"                                                                                   '04-Cnae
            '****************************************************************************************************************************
            RY = RY + 1
            RY540 = RY540 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_Y540.MoveNext
       Wend
    End If
    Set TblCons_Y540 = Nothing
End Sub
Private Sub Registro_Y580()
    Exit Sub
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y580 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y580 "
    LblMns.Caption = "REGISTRO Y580": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfPolitico" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY  Cnpj,Beneficiario,FormaDoacao"
    Set TblCons_Y580 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y580.EOF) Then
       TblCons_Y580.MoveFirst
       While Not (TblCons_Y580.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "Y580"; "|";                                                                                                '01-Tipo
            Print #1, PFormat(TblCons_Y580("Cnpj"), "{##############}"); "|";                                                     '02-CNPJCPF
            Print #1, TblCons_Y580("Beneficiario"); "|";                                                                          '03-BENEFICIARIO
            Print #1, TblCons_Y580("FormaDoacao"); "|";                                                                           '04-FORMADOACAO
            Print #1, Trim(PFormat(TblCons_Y580("Valor"), "9999999999#,##")); "|"                                                 '05-Valor
            '****************************************************************************************************************************
            RY = RY + 1
            RY580 = RY580 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_Y580.MoveNext
       Wend
    End If
    Set TblCons_Y580 = Nothing
End Sub
Private Sub Registro_Y600()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y600 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y600 "
    LblMns.Caption = "REGISTRO Y600": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + "                SELECT * FROM ContSpedEcfSocioEmp" + Chr(13)
    SQL = SQL + "                WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "               ) A" + Chr(13)
    SQL = SQL + " ORDER BY  NomeSocio"
    Set TblCons_Y600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y600.EOF) Then
       TblCons_Y600.MoveFirst
       While Not (TblCons_Y600.EOF)
            '****************************************************************************************************************************
            Print #1, "|";
            Print #1, "Y600"; "|";                                                                                                '01-Tipo
            Print #1, Format(TblCons_Y600("DataAltSoc"), "DDMMYYYY"); "|";                                                        '02-Data da Alteração no Quadro Societário
            If MNull(TblCons_Y600("DataFimSoc")) = "" Or MNull(TblCons_Y600("DataFimSoc")) = "31/12/2099" Then
               Print #1, "|";                                                                                                     '03-Data Final do Quadro Societário
            Else
                If CDate(TblCons_Y600("DataFimSoc")) > CDate("31/12/2016") Then
                   Print #1, "|";
                Else
                   Print #1, Format(TblCons_Y600("DataFimSoc"), "DDMMYYYY"); "|";
                End If
            End If
            Print #1, TblCons_Y600("Pais"); "|";                                                                                  '04-País de Residência
            Print #1, TblCons_Y600("IndQualificSocio"); "|";                                                                      '05-Indicador de Qualificação do Sócio
            Print #1, MDispCnpjCpf(MNull(TblCons_Y600("CnpjCpf"))); "|";                                                          '06-CPF ou CNPJ do Sócio ou Titular
            Print #1, TblCons_Y600("NomeSocio"); "|";                                                                             '07-Nome/Nome empresariado Sócio
            Print #1, TblCons_Y600("Qualif"); "|";                                                                                '08-Qualificação do Sócio ou Titular
            Print #1, Trim(PFormat(TblCons_Y600("PercCapTot"), "999#")); "|";                                                     '09-PercCapTot
            Print #1, Trim(PFormat(TblCons_Y600("PercCapVot"), "999#")); "|";                                                     '10-PercCapVot
            If MNull(TblCons_Y600("Cpfreplegal")) <> "" Then
                Print #1, Right(PFormat(TblCons_Y600("Cpfreplegal"), "{###########}"), 11); "|";                                  '11-CPF do Representante Legal
            Else
               Print #1, "|";
            End If
            Print #1, MNull(TblCons_Y600("Qualifreplegal")); "|";                                                                 '12-Qualificação do Representante Legal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '13-Remuneração
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '14-Remuneração
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '15-Remuneração
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                    '16-Remuneração
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|"                                                                     '17-Remuneração
            '****************************************************************************************************************************
            RY = RY + 1
            RY600 = RY600 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_Y600.MoveNext
       Wend
    End If
    Set TblCons_Y600 = Nothing
End Sub
Private Sub Registro_Y665()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y665 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y665 "
    LblMns.Caption = "REGISTRO Y665": DoEvents
    '****************************************************************************************************************************
    If OptPeriodo(0).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(1).Value = True Then
        If AnoTriMes = 1 Then DtInicio = "01" + Right(TxtDataInicio, 2): DtTermino = "03" + Right(TxtDataTermino, 2)
        If AnoTriMes = 2 Then DtInicio = "04" + Right(TxtDataInicio, 2): DtTermino = "06" + Right(TxtDataTermino, 2)
        If AnoTriMes = 3 Then DtInicio = "07" + Right(TxtDataInicio, 2): DtTermino = "09" + Right(TxtDataTermino, 2)
        If AnoTriMes = 4 Then DtInicio = "10" + Right(TxtDataInicio, 2): DtTermino = "12" + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    If OptPeriodo(2).Value = True Then
        DtInicio = PFormat("01", "##") + Right(TxtDataInicio, 2): DtTermino = PFormat(AnoTriMes, "##") + Right(TxtDataTermino, 2)
    End If
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoEcfTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoSaldoEcfTmp " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor, " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " SaldoInicial, " + Chr(13)
    SQL = SQL + " Debito, " + Chr(13)
    SQL = SQL + " Credito, " + Chr(13)
    SQL = SQL + " SaldoFinal, " + Chr(13)
    SQL = SQL + " Classificacao, " + Chr(13)
    SQL = SQL + " Elementar  " + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MDataAtu(TxtDataTermino)) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Excluindo Lançamentos Lote 999999 ..."
    '****************************************************************************************************************************
    SQL = " SELECT Debite,Credite,SUM(Valor) AS Valor " + Chr(13)
    SQL = SQL + " FROM  (" + Chr(13)
    SQL = SQL + "                 SELECT L.Debite,'XXXXX-X' AS Credite,L.Valor" + Chr(13)
    SQL = SQL + "                 FROM  ContLancamento L" + Chr(13)
    SQL = SQL + "                 WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') = " + MSqlStr(MDataAtu(TxtDataTermino)) + Chr(13)
    SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "                 UNION ALL" + Chr(13)
    SQL = SQL + "                 SELECT 'XXXXX-X' AS Debite,L.Credite,L.Valor" + Chr(13)
    SQL = SQL + "                 FROM  ContLancamento L" + Chr(13)
    SQL = SQL + "                 WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                 AND   TO_CHAR(L.Data,'MMRR') = " + MSqlStr(MDataAtu(TxtDataTermino)) + Chr(13)
    SQL = SQL + "                 AND   L.Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + " GROUP BY Debite,Credite"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Debite = TblCons("Debite")
            Credite = TblCons("Credite")
            Valor = TblCons("Valor")
            '********************************************************************************************************************
            If Debite <> "XXXXX-X" Then
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoEcfTmp SET " + Chr(13)
                SQL = SQL + " Debito = Debito - " + MSqlNum(Valor) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(Valor) + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Debite)
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            If Credite <> "XXXXX-X" Then
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContPlanoSaldoEcfTmp SET " + Chr(13)
                SQL = SQL + " Credito = Credito - " + MSqlNum(Valor) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(Valor) + Chr(13)
                SQL = SQL + " WHERE Redutor = " + MSqlStr(Credite)
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y665 "
    LblMns.Caption = "REGISTRO Y665": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM  " + "T" + UsuarioCodigo + "_ContPlanoSaldoEcfTmp" + Chr(13)
    SQL = SQL + " WHERE SaldoFinal <> 0" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons_Y665 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y665.EOF) Then
        TblCons_Y665.MoveFirst
        While Not (TblCons_Y665.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Print #1, "|";
            Print #1, "Y665"; "|";                                                                                                       '01-Tipo
            Print #1, TblCons_Y665("Classificacao"); "|";                                                                                '02-Código da Conta
            Print #1, "|";                                                                                                               '03-CCusto
            Print #1, Trim(PFormat(Abs(TblCons_Y665("SaldoFinal")), "9999999999#,##")); "|";                                             '04-Saldo Societário
            Print #1, MDC(TblCons_Y665("SaldoFinal")); "|";                                                                              '05-Situação do Saldo Societário
            Print #1, Trim(PFormat(Abs(TblCons_Y665("SaldoFinal")), "9999999999#,##")); "|";                                             '06-Saldo Fiscal
            Print #1, MDC(TblCons_Y665("SaldoFinal")); "|";                                                                              '07-Situação do Saldo Fiscal
            Print #1, Trim(PFormat(0, "9999999999#,##")); "|";                                                                           '08-Saldo Diferença
            Print #1, MDC(0); "|";                                                                                                       '09-Situação do Saldo Diferença
            Print #1, "D"; "|";                                                                                                          '10-Método
            Print #1, "|";                                                                                                               '11-Código da Subconta
            Print #1, "|";                                                                                                               '12-Código do Centro de Custos
            Print #1, "|";                                                                                                               '13-Código da Subconta Auxiliar
            Print #1, "|"                                                                                                                '14-Código do Centro de Custos da Subconta Auxiliar
            '********************************************************************************************************************
            RY = RY + 1
            RY665 = RY665 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '********************************************************************************************************************
            TblCons_Y665.MoveNext
        Wend
    End If
    Set TblCons_Y665 = Nothing
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub Registro_Y671()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y671 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y671 "
    LblMns.Caption = "REGISTRO Y671": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfY671" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + " ORDER BY  Data,Registro"
    Set TblCons_Y671 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y671.EOF) Then
       TblCons_Y671.MoveFirst
       While Not (TblCons_Y671.EOF)
            Print #1, "|";
            Print #1, "Y671"; "|";                                                                                                '01-Tipo
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Aq_Maq"), "9999999999#,##")); "|";                                            '02-Aquisição de Máquinas, Aparelhos, Instrumentos e Equipamentos Novos
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Doa_Crianca"), "9999999999#,##")); "|";                                       '03-Doação aos Fundos dos Direitos da Criança e do Adolescente
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Doa_Idoso"), "9999999999#,##")); "|";                                         '04-Doação aos Fundos Nacional, Estaduais ou Municipais do Idoso
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Aq_Imobilizado"), "9999999999#,##")); "|";                                    '05-Aquisições para o Ativo Imobilizado
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Bx_Imobilizado"), "9999999999#,##")); "|";                                    '06-Baixas do Ativo Imobilizado
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Inc_Ini"), "9999999999#,##")); "|";                                           '07-Bens Sujeitos ao Incentivo de que Trata a Lei no 11.051/2004 no Início do Período
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Inc_Fin"), "9999999999#,##")); "|";                                           '08-Bens Sujeitos ao Incentivo de que Trata a Lei no 11.051/2004 no Fim do Período
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Csll_DepRec_Ini"), "9999999999#,##")); "|";                                   '09-Saldo de Créditos de CSLL sobre Depreciação no Início do Período
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Oc_Sem_Iof"), "9999999999#,##")); "|";                                        '10-Valor das Operações de Câmbio com Isenção de IOF
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Folha_Aliq_Red"), "9999999999#,##")); "|";                                    '11-Valor Total da Folha Sujeita à Alíquota Reduzida de que Trata a Lei nº 11.774/2008
            Print #1, Trim(PFormat(TblCons_Y671("Vl_Aliq_Red"), "9999999999#,##")); "|";                                          '12-Alíquota Reduzida de que Trata a Lei no 11.774/2008
            Print #1, TblCons_Y671("Ind_Alter_Capital"); "|";                                                                     '13-Alteração de Capital na Forma dos art. 22 e 23 da Lei no 9.249/1995
            Print #1, TblCons_Y671("Ind_Bcn_Csll"); "|"                                                                           '14-Opção pela Escrituração, no Ativo, da Base de Cálculo Negativa da CSLL (MP no 1.807/1999, art. 8º)
            '****************************************************************************************************************************
            RY = RY + 1
            RY671 = RY671 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_Y671.MoveNext
        Wend
    End If
    Set TblCons_Y671 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_Y672()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y672 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO Y672 "
    LblMns.Caption = "REGISTRO Y672": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContSpedEcfY672" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + " ORDER BY  Data,Registro"
    Set TblCons_Y672 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons_Y672.EOF) Then
       TblCons_Y672.MoveFirst
       While Not (TblCons_Y672.EOF)
            Print #1, "|";
            Print #1, "Y672"; "|";                                                                                                '01-Tipo
            Print #1, Trim(PFormat(TblCons_Y672("Vl_CapItal_Ant"), "9999999999#,##")); "|";                                       '02-Capital Registrado do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Capital"), "9999999999#,##")); "|";                                           '03-Capital Registrado
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Estoque_Ant"), "9999999999#,##")); "|";                                       '04-Estoques do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Estoques"), "9999999999#,##")); "|";                                          '05-Estoques
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Caixa_Ant"), "9999999999#,##")); "|";                                         '06-Saldo de Caixa e Bancos do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Caixa"), "9999999999#,##")); "|";                                             '07-Saldo de Caixa e Bancos
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Aplic_Fin_Ant"), "9999999999#,##")); "|";                                     '08-Saldo de Aplicações Financeiras do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Aplic_Fin"), "9999999999#,##")); "|";                                         '09-Saldo de Aplicações Financeiras:
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Cta_Rec_Ant"), "9999999999#,##")); "|";                                       '10-Contas a Receber do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Cta_Rec"), "9999999999#,##")); "|";                                           '11-Contas a Receber
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Cta_Pag_Ant"), "9999999999#,##")); "|";                                       '12-Contas a Pagar do Ano Anterior
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Cta_Pag"), "9999999999#,##")); "|";                                           '13-Contas a Pagar
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Compra_Merc"), "9999999999#,##")); "|";                                       '14-Compras de Mercadorias no Ano-Calendário
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Compra_Ativo"), "9999999999#,##")); "|";                                      '15-Compras de Elementos do Ativo no Ano-Calendário
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Receitas"), "9999999999#,##")); "|";                                          '16-Receitas e Rendimentos Não Tributáveis ou Tributados Exclusivamente na Fonte;
            Print #1, Trim(PFormat(TblCons_Y672("Tot_Ativo"), "9999999999#,##")); "|";                                            '17-Total do Ativo: Valor total do Ativo no fim do “Ano da Declaração”.
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Folha"), "9999999999#,##")); "|";                                             '18-Valor Total da Folha Sujeita à Alíquota Reduzida
            Print #1, Trim(PFormat(TblCons_Y672("Vl_Aliq_Red"), "9999999999#,##")); "|";                                          '19-Alíquota Reduzida
            Print #1, TblCons_Y672("Ind_Reg_Apur"); "|";                                                                          '20-Regime de Apuração das Receitas - 1 Caixa 2-Competencia
            Print #1, TblCons_Y672("Ind_Aval_Estoq"); "|"                                                                         '21-Método de Avaliação de Estoques
            '****************************************************************************************************************************
            RY = RY + 1
            RY672 = RY672 + 1
            R9999 = R9999 + 1
            AnalisaLinha
            '****************************************************************************************************************************
            TblCons_Y672.MoveNext
        Wend
    End If
    Set TblCons_Y672 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_Y990()
    '****************************************************************************************************************************
    '********************************************* REGISTRO Y990 ****************************************************************
    '****************************************************************************************************************************
    Print #1, "|";
    Print #1, "Y990"; "|";                                                                                                       '01-Tipo de Registro
    Print #1, CStr(RY); "|"                                                                                                      '02-Quantidade de Total de Registros
    '****************************************************************************************************************************
    RY990 = RY990 + 1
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
    If R0010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0010, "99999999999999")); "|"                                                                    'TOTAL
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
    If R0030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0030"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0030, "99999999999999")); "|"                                                                    'TOTAL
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
    If R0930 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "0930"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(R0930, "99999999999999")); "|"                                                                    'TOTAL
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
    If RC001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC040 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C040"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC040, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC050 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C050"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC050, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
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
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C150"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC155 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C155"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC155, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC350 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C350"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC350, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RC355 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "C355"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RC355, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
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
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RE001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "E001"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RE001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RE010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "E010"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RE010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RE015 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "E015"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RE015, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RE990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "E990"; "|";                                                                                                   'REGISTRO
        Print #1, Trim(PFormat(RE990, "99999999999999")); "|"                                                                    'TOTAL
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
        Print #1, "J001"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ050 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J050"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ050, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ051 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J051"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ051, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RJ053 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "J053"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ053, "99999999999999")); "|"                                                                    'TOTAL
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
        Print #1, "J100"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ100, "99999999999999")); "|"                                                                    'TOTAL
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
        Print #1, "J990"; "|";                                                                                                   'RJGISTRO
        Print #1, Trim(PFormat(RJ990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K001"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K030"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK155 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K155"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK155, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK156 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K156"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK156, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RK355 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K355"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK355, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK915 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K915"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK915, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK935 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K935"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK935, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K001"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK050 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K050"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK050, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK051 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K051"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK051, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK053 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K053"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK053, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RK355 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K355"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK355, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK356 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K356"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK356, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RK990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "K990"; "|";                                                                                                   'RKGISTRO
        Print #1, Trim(PFormat(RK990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RL001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L001"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RL030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L030"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RL100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L100"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RL200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L200"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RL210 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L210"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL210, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RL990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "L990"; "|";                                                                                                   'RLGISTRO
        Print #1, Trim(PFormat(RL990, "99999999999999")); "|"                                                                    'TOTAL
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
        Print #1, "M001"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM010 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M010"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM010, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M030"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM300 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M300"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM300, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM305 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M305"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM305, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM310 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M310"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM310, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM312 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M312"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM312, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM315 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M315"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM315, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM350 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M350"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM350, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM355 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M355"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM355, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM360 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M360"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM360, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM362 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M362"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM362, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM365 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M365"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM365, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM410 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M410"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM410, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM415 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M415"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM415, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RM500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "M500"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM500, "99999999999999")); "|"                                                                    'TOTAL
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
        Print #1, "M990"; "|";                                                                                                   'RMGISTRO
        Print #1, Trim(PFormat(RM990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N001"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N030"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N500"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN620 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N620"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN620, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN630 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N630"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN630, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RN650 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N650"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN650, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN660 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N660"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN660, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN670 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N670"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN670, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RN990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "N990"; "|";                                                                                                   'RNGISTRO
        Print #1, Trim(PFormat(RN990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P001"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP030 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P030"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP030, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP100 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P100"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP100, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP150 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P150"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP150, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP200 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P200"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP200, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP300 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P300"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP300, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP400 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P400"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP400, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP500 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P500"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP500, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP650 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P650"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP650, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RP990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "P990"; "|";                                                                                                   'RPGISTRO
        Print #1, Trim(PFormat(RP990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RX001 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "X001"; "|";                                                                                                   'RXGISTRO
        Print #1, Trim(PFormat(RX001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RX990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "X990"; "|";                                                                                                   'RXGISTRO
        Print #1, Trim(PFormat(RX990, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY001 <> 0 Then
         Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y001"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY001, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY540 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y540"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY540, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY580 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y580"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY580, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY600 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y600"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY600, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY665 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y665"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY665, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY671 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y671"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY671, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
     '****************************************************************************************************************************
    If RY672 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y672"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY672, "99999999999999")); "|"                                                                    'TOTAL
        '************************************************************************************************************************
        T9 = T9 + 1
        R9900 = R9900 + 1
        R9999 = R9999 + 1
        AnalisaLinha
    End If
    '****************************************************************************************************************************
    If RY990 <> 0 Then
        Print #1, "|";
        Print #1, "9900"; "|";                                                                                                   'TIPO
        Print #1, "Y990"; "|";                                                                                                   'RYGISTRO
        Print #1, Trim(PFormat(RY990, "99999999999999")); "|"                                                                    'TOTAL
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
Public Function MDispCnpjCpf(ByVal Cpo As String) As String
    Cnpj_Cpf = PFormat(Cpo, "{##############}")
    GetCgcCpf = Cpo
    ValidarCgcCpf
    If InvCgcCpf = False And TipCgc% = 1 Then
       MDispCnpjCpf = Mid(Cnpj_Cpf, 4, 11)
       Exit Function
    End If
    If InvCgcCpf = False And TipCgc% = 2 Then
       MDispCnpjCpf = Cnpj_Cpf
       Exit Function
    End If
    MDispCnpjCpf = "00000000000000"
    Exit Function
End Function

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


