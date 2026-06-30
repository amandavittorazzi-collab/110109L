VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadTipoMovimento 
   Caption         =   "Cadastro de Tipo de Movimentos"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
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
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5985
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4450
         Left            =   570
         TabIndex        =   1
         Top             =   600
         Width           =   10125
         _ExtentX        =   17859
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
         Tab(0).Control(0)=   "Label11"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label10"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label8"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblCCDescricao"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblCFDescricao"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "LblCrediteDescricao"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "LblDebiteDescricao"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "LblGrupoDescricao"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label4"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label3"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "LblContabilidade"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "LblDebite"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "LblCredite"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "LblCf"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "LblHistorico"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "TxtSituacaoFe"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "TxtSituacaoFt"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "TxtSituacao"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "TxtGrupo"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "TxtCC"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "TxtContabilidade"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "TxtDebite"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "TxtCredite"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "TxtCf"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "Frame2"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "SSFrame2"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "SSFrame3"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "TxtHistorico"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).ControlCount=   28
         TabCaption(1)   =   "Tipos Vínculados"
         TabPicture(1)   =   "FrmCadTipoMovimento.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "TxtTipoPagamento"
         Tab(1).Control(1)=   "FraTipoGems"
         Tab(1).Control(2)=   "TxtFiscalVista"
         Tab(1).Control(3)=   "TxtIss"
         Tab(1).Control(4)=   "TxtIrrf"
         Tab(1).Control(5)=   "TxtIpi"
         Tab(1).Control(6)=   "TxtCofins"
         Tab(1).Control(7)=   "TxtPis"
         Tab(1).Control(8)=   "TxtIcms"
         Tab(1).Control(9)=   "TxtCfop"
         Tab(1).Control(10)=   "TxtCfopES"
         Tab(1).Control(11)=   "TxtCfopSt"
         Tab(1).Control(12)=   "SSFrame1"
         Tab(1).Control(13)=   "LblTipoPagamentoDescricao"
         Tab(1).Control(14)=   "Lbls(4)"
         Tab(1).Control(15)=   "Lblss(1)"
         Tab(1).Control(16)=   "LblFiscalVistaDescricao"
         Tab(1).Control(17)=   "LblIss(0)"
         Tab(1).Control(18)=   "LblIrrf"
         Tab(1).Control(19)=   "LblIpi"
         Tab(1).Control(20)=   "LblCofins"
         Tab(1).Control(21)=   "LblPis"
         Tab(1).Control(22)=   "LblIcms"
         Tab(1).Control(23)=   "LblCfop"
         Tab(1).Control(24)=   "Label2"
         Tab(1).Control(25)=   "LblIcmsDescricao"
         Tab(1).Control(26)=   "LblPisDescricao"
         Tab(1).Control(27)=   "LblCofinsDescricao"
         Tab(1).Control(28)=   "LblIpiDescricao"
         Tab(1).Control(29)=   "LblIrrfDescricao"
         Tab(1).Control(30)=   "LblIssDescricao"
         Tab(1).Control(31)=   "LblCfopDescricao"
         Tab(1).Control(32)=   "LblCfopSTDescricao"
         Tab(1).Control(33)=   "Label9"
         Tab(1).ControlCount=   34
         TabCaption(2)   =   "Incidências"
         TabPicture(2)   =   "FrmCadTipoMovimento.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "TxtEntradaCm"
         Tab(2).Control(1)=   "TxtAjustaPrecoGems"
         Tab(2).Control(2)=   "TxtEstoqueFat"
         Tab(2).Control(3)=   "TxtBonificacaoCM"
         Tab(2).Control(4)=   "TxtDocumentoEspecieRec"
         Tab(2).Control(5)=   "TxtCxRecbto"
         Tab(2).Control(6)=   "TxtCaixaEstorno"
         Tab(2).Control(7)=   "TxtCxPgto"
         Tab(2).Control(8)=   "HScroll1"
         Tab(2).Control(9)=   "TxtCaixaPosNeg"
         Tab(2).Control(10)=   "TxtCaixaTransfDif"
         Tab(2).Control(11)=   "TxtCaixaTransfBcoDef"
         Tab(2).Control(12)=   "TxtBonificacao"
         Tab(2).Control(13)=   "TxtCaixaTransfBco"
         Tab(2).Control(14)=   "TxtCaixaReceber"
         Tab(2).Control(15)=   "TxtFaturaCusto"
         Tab(2).Control(16)=   "TxtJurDesc"
         Tab(2).Control(17)=   "TxtBloqCompra"
         Tab(2).Control(18)=   "TxtCaixa"
         Tab(2).Control(19)=   "TxtComissaoRemessa"
         Tab(2).Control(20)=   "TxtEmbalagemUnitaria"
         Tab(2).Control(21)=   "TxtOutra_4"
         Tab(2).Control(22)=   "TxtOutra_3"
         Tab(2).Control(23)=   "TxtOutra_2"
         Tab(2).Control(24)=   "TxtOutra_1"
         Tab(2).Control(25)=   "TxtEstoqueEntradaDv"
         Tab(2).Control(26)=   "TxtEstoqueSaidaDv"
         Tab(2).Control(27)=   "TxtEstoqueentrada"
         Tab(2).Control(28)=   "TxtEstoquesaida"
         Tab(2).Control(29)=   "TxtFinanceiro"
         Tab(2).Control(30)=   "TxtReceber"
         Tab(2).Control(31)=   "TxtComissao"
         Tab(2).Control(32)=   "TxtPrazo"
         Tab(2).Control(33)=   "TxtVista"
         Tab(2).Control(34)=   "TxtCusto"
         Tab(2).Control(35)=   "TxtLivrosm3"
         Tab(2).Control(36)=   "TxtLivrosps"
         Tab(2).Control(37)=   "TxtLivrosdip"
         Tab(2).Control(38)=   "TxtLivrosipi"
         Tab(2).Control(39)=   "TxtLivrosIcms"
         Tab(2).Control(40)=   "TxtPagar"
         Tab(2).Control(41)=   "TxtDevolucao"
         Tab(2).Control(42)=   "TxtDocumentoEspecie"
         Tab(2).Control(43)=   "TxtFidelidade"
         Tab(2).Control(44)=   "TxtDescDedut"
         Tab(2).Control(45)=   "TxtDescDedutDupl"
         Tab(2).Control(46)=   "Label38"
         Tab(2).Control(47)=   "Label32"
         Tab(2).Control(48)=   "Label31"
         Tab(2).Control(49)=   "Label30"
         Tab(2).Control(50)=   "Label29"
         Tab(2).Control(51)=   "Label27"
         Tab(2).Control(52)=   "Label6(2)"
         Tab(2).Control(53)=   "Label26"
         Tab(2).Control(54)=   "Label25"
         Tab(2).Control(55)=   "Label20"
         Tab(2).Control(56)=   "Label19"
         Tab(2).Control(57)=   "Label6(1)"
         Tab(2).Control(58)=   "Label16"
         Tab(2).Control(59)=   "Label14"
         Tab(2).Control(60)=   "LblOutra_5"
         Tab(2).Control(61)=   "LblOutra_4"
         Tab(2).Control(62)=   "LblOutra_3"
         Tab(2).Control(63)=   "LblOutra_2"
         Tab(2).Control(64)=   "LblOutra_1"
         Tab(2).Control(65)=   "LblEstoqueoutraentrada"
         Tab(2).Control(66)=   "LblEstoqueoutrasaida"
         Tab(2).Control(67)=   "LblEstoqueentrada"
         Tab(2).Control(68)=   "LblEstoquesaida"
         Tab(2).Control(69)=   "LblFinanceiro"
         Tab(2).Control(70)=   "LblReceber"
         Tab(2).Control(71)=   "LblComissao"
         Tab(2).Control(72)=   "LblPrazo"
         Tab(2).Control(73)=   "LblVista"
         Tab(2).Control(74)=   "LblCusto"
         Tab(2).Control(75)=   "LblLivrosm3"
         Tab(2).Control(76)=   "LblLivrosps"
         Tab(2).Control(77)=   "LblLivrosdip"
         Tab(2).Control(78)=   "LblLivrosipi"
         Tab(2).Control(79)=   "LblLivroicms"
         Tab(2).Control(80)=   "Label1"
         Tab(2).Control(81)=   "Label5"
         Tab(2).Control(82)=   "Label6(0)"
         Tab(2).Control(83)=   "Label7"
         Tab(2).Control(84)=   "Label12"
         Tab(2).Control(85)=   "Label13"
         Tab(2).ControlCount=   86
         TabCaption(3)   =   "Sped"
         TabPicture(3)   =   "FrmCadTipoMovimento.frx":035E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "TxtTransporte"
         Tab(3).Control(1)=   "TxtEnergiaEletrica"
         Tab(3).Control(2)=   "TxtTelecomunicacao"
         Tab(3).Control(3)=   "Label35"
         Tab(3).Control(4)=   "Label34"
         Tab(3).Control(5)=   "Label33"
         Tab(3).ControlCount=   6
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   169
            Top             =   930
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
            Left            =   -72795
            MaxLength       =   1
            TabIndex        =   192
            ToolTipText     =   "Desconto Dedutível apenas na Duplicata (Contas a Pagar)"
            Top             =   1245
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
            Left            =   -72795
            MaxLength       =   1
            TabIndex        =   190
            ToolTipText     =   "Desconto Dedutível na Base de Calculo Contábil das GEMS"
            Top             =   960
            Width           =   235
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
            Left            =   -72795
            MaxLength       =   1
            TabIndex        =   194
            ToolTipText     =   "Informe (J)uros  ou  (D)esconto   para ser aceito no Pagar"
            Top             =   1530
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   163
            ToolTipText     =   "Quando marcado e combinado com os flags da efetivação de estoque ajustará Custos de Reposição e Vendas  "
            Top             =   4050
            Width           =   235
         End
         Begin VB.TextBox TxtHistorico 
            Height          =   510
            Left            =   1500
            MaxLength       =   512
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   32
            ToolTipText     =   "A Descrição efetuada aqui será o início do histórico dos lançamentos automaticos da contabilidade"
            Top             =   2520
            Width           =   8370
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   161
            ToolTipText     =   "Analisar Estoque quando estiver Digitando Pedidos"
            Top             =   3780
            Width           =   235
         End
         Begin Threed.SSFrame SSFrame3 
            Height          =   615
            Left            =   6405
            TabIndex        =   40
            Top             =   1740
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
               TabIndex        =   42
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
               TabIndex        =   41
               Top             =   255
               Width           =   2460
            End
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   1275
            Left            =   6400
            TabIndex        =   33
            Top             =   350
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
               TabIndex        =   37
               Top             =   570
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
               TabIndex        =   39
               Top             =   915
               Width           =   285
            End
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
               TabIndex        =   35
               ToolTipText     =   "Quando marcado o sistema assume o Débito e Crédito e não o Banco de Origem"
               Top             =   210
               Width           =   285
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "&Concatena Débitos  no Diário e Razão :"
               Height          =   210
               Left            =   100
               TabIndex        =   36
               Top             =   570
               Width           =   2820
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Concatenar Créditos no Diário e Razão :"
               Height          =   210
               Left            =   100
               TabIndex        =   38
               Top             =   915
               Width           =   2895
            End
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               Caption         =   "&Ignorar Vínculo Cta.Bco (D/C- Financ) :"
               Height          =   210
               Left            =   100
               TabIndex        =   34
               Top             =   210
               Width           =   2805
            End
         End
         Begin VB.TextBox TxtBonificacaoCM 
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
            Left            =   -66270
            MaxLength       =   1
            TabIndex        =   188
            ToolTipText     =   "Quando marcado na entrada REAJUSTARÁ o C.Médio de Estoque"
            Top             =   3525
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
            Left            =   -72310
            MaxLength       =   2
            TabIndex        =   126
            ToolTipText     =   "Informar a espécie Default para os documentos vinculados"
            Top             =   3200
            Width           =   400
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   132
            ToolTipText     =   "Marcar para os Tipos que o Recebimentos (D)  é lançada diretamente s/notas e/ou Boletos de recebimento-Recebimentos Futuros"
            Top             =   4045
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
            Left            =   -69210
            MaxLength       =   1
            TabIndex        =   143
            ToolTipText     =   "Estorno de Valores da Matriz no Boletim da Filial-Filial não Excluirá "
            Top             =   1200
            Width           =   235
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   130
            ToolTipText     =   "Marcar para os Tipos que a despesas (C)  é lançada diretamente s/processo de pagamento-Pagamentos Futuros"
            Top             =   3770
            Width           =   235
         End
         Begin VB.HScrollBar HScroll1 
            Height          =   30
            Left            =   -69450
            TabIndex        =   208
            Top             =   540
            Width           =   30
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
            Left            =   -69210
            MaxLength       =   1
            TabIndex        =   135
            ToolTipText     =   "Informe (E)ntrada ou ( S)aída  para obrigar no Boletim,caso não informado aceitará ambos"
            Top             =   635
            Width           =   235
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   142
            ToolTipText     =   "Aceitará estorno através de vale (Trocas de Ch x Dn)-Gerencial "
            Top             =   1205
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
            Left            =   -69210
            MaxLength       =   3
            TabIndex        =   140
            ToolTipText     =   "Banco Padrão-qdo.Branco aceitará qq um dif.do Cod.100 "
            Top             =   920
            Width           =   555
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   187
            ToolTipText     =   "Quando marcado na entrada será estornado o custo ..."
            Top             =   3525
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   139
            ToolTipText     =   "Obrigatório informar Banco no Fechamento"
            Top             =   920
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   137
            ToolTipText     =   "Obrigatório a ter lançamentos na  Aba de Vendas a Prazo do Boletim"
            Top             =   635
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   167
            ToolTipText     =   "Marcar para que o Faturamento seja a Custo Final-Atenção para devoluções que deverá pegar da ultima entrada"
            Top             =   635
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   179
            ToolTipText     =   "Informe (J)uros  ou  (D)esconto   para ser aceito no Pagar"
            Top             =   2385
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   185
            ToolTipText     =   "Quando marcado na entrada será obrigatório ter Pedido e os Produtos e Custo do Pedido"
            Top             =   3240
            Width           =   235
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
            Left            =   60
            TabIndex        =   43
            Top             =   3060
            Width           =   9975
            Begin VB.TextBox TxtCstCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   9240
               MaxLength       =   3
               TabIndex        =   58
               Top             =   700
               Width           =   500
            End
            Begin VB.TextBox TxtCstPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4200
               MaxLength       =   3
               TabIndex        =   52
               Top             =   700
               Width           =   500
            End
            Begin VB.TextBox TxtCreditoCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7230
               MaxLength       =   8
               TabIndex        =   54
               ToolTipText     =   "1-Trib. 2-Isento 3-ST 4-Outras  [Branco] Não Entra "
               Top             =   700
               Width           =   250
            End
            Begin VB.TextBox TxtCreditoPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2130
               MaxLength       =   8
               TabIndex        =   48
               ToolTipText     =   "1-Trib. 2-Isento 3-ST 4-Outras  [Branco] Não Entra "
               Top             =   700
               Width           =   250
            End
            Begin VB.TextBox TxtDecreto 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1290
               MaxLength       =   4
               TabIndex        =   45
               ToolTipText     =   "Informe o Decreto que assumirá no lançamento quando não informado"
               Top             =   300
               Width           =   820
            End
            Begin VB.TextBox TxtCreditoPisPer 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2400
               TabIndex        =   49
               Top             =   700
               Width           =   1080
            End
            Begin VB.TextBox TxtCreditoCofinsPer 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7500
               TabIndex        =   55
               Top             =   700
               Width           =   1080
            End
            Begin VB.Label Label36 
               AutoSize        =   -1  'True
               Caption         =   "&Cst :"
               Height          =   210
               Left            =   8880
               TabIndex        =   57
               Top             =   700
               Width           =   330
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "&Cst :"
               Height          =   210
               Left            =   3840
               TabIndex        =   51
               Top             =   700
               Width           =   330
            End
            Begin VB.Label LblIss 
               AutoSize        =   -1  'True
               Caption         =   "&Decreto :"
               Height          =   210
               Index           =   3
               Left            =   255
               TabIndex        =   44
               Top             =   300
               Width           =   660
            End
            Begin VB.Label LblDecretoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2130
               TabIndex        =   46
               Top             =   300
               Width           =   7575
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Débito e Crédito de PIS :"
               Height          =   210
               Index           =   3
               Left            =   255
               TabIndex        =   47
               Top             =   700
               Width           =   1725
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Débito e Crédito de COFINS :"
               Height          =   210
               Index           =   4
               Left            =   5010
               TabIndex        =   53
               Top             =   700
               Width           =   2055
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "%"
               Height          =   210
               Left            =   8610
               TabIndex        =   56
               ToolTipText     =   "700"
               Top             =   700
               Width           =   150
            End
            Begin VB.Label Label37 
               AutoSize        =   -1  'True
               Caption         =   "%"
               Height          =   210
               Left            =   3570
               TabIndex        =   50
               Top             =   700
               Width           =   150
            End
         End
         Begin VB.TextBox TxtTipoPagamento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   89
            Top             =   3570
            Width           =   500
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   134
            ToolTipText     =   "Válido para o Fechamento de Caixa (Não será aceito no Boletim se não Marcado ou na Entrada e Saida)"
            Top             =   350
            Width           =   235
         End
         Begin Threed.SSFrame FraTipoGems 
            Height          =   2505
            Left            =   -68130
            TabIndex        =   94
            Top             =   1410
            Width           =   2745
            _Version        =   65536
            _ExtentX        =   4842
            _ExtentY        =   4410
            _StockProps     =   14
            Caption         =   "TIPO GEMS"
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
            Begin VB.CheckBox ChkTipo 
               Caption         =   "8-Distribuição"
               Height          =   255
               Index           =   8
               Left            =   500
               TabIndex        =   102
               Top             =   1700
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "7-Saída Faturamento"
               Height          =   255
               Index           =   7
               Left            =   500
               TabIndex        =   101
               Top             =   1500
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "6-Devoluções"
               Height          =   255
               Index           =   6
               Left            =   500
               TabIndex        =   100
               Top             =   1300
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "5-Inventário"
               Height          =   255
               Index           =   5
               Left            =   500
               TabIndex        =   99
               Top             =   1100
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "4-Saídas Diversas"
               Height          =   255
               Index           =   4
               Left            =   500
               TabIndex        =   98
               Top             =   900
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "3-Entradas Diversas"
               Height          =   255
               Index           =   3
               Left            =   500
               TabIndex        =   97
               Top             =   700
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "2-Transferências"
               Height          =   255
               Index           =   2
               Left            =   500
               TabIndex        =   96
               Top             =   500
               Width           =   2000
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "1-Entrada Compras"
               Height          =   255
               Index           =   1
               Left            =   500
               TabIndex        =   95
               Top             =   300
               Width           =   2000
            End
            Begin VB.Label Label15 
               Caption         =   "Caso não haja nenhum check a GEMS aceitará qualquer evento"
               ForeColor       =   &H000000FF&
               Height          =   495
               Left            =   210
               TabIndex        =   103
               Top             =   1900
               Width           =   2475
            End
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   123
            Top             =   2915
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   183
            Top             =   2955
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   181
            Top             =   2670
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   173
            Top             =   1530
            Width           =   235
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   165
            Top             =   350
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
            Left            =   -66530
            MaxLength       =   10
            TabIndex        =   171
            Top             =   1245
            Width           =   1020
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   159
            Top             =   3485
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   157
            Top             =   3200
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   155
            Top             =   2915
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   153
            Top             =   2630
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   128
            ToolTipText     =   "Permitirá o Lançamento no Financeiro"
            Top             =   3485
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   125
            Top             =   3200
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   121
            Top             =   2630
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   119
            Top             =   2345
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   117
            Top             =   2060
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   115
            Top             =   1775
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   113
            Top             =   1490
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   111
            Top             =   1205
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   109
            Top             =   920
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   107
            Top             =   635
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
            Left            =   -72550
            MaxLength       =   1
            TabIndex        =   105
            Top             =   350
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   145
            Top             =   1490
            Width           =   235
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   147
            Top             =   1775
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
            Left            =   -69450
            MaxLength       =   2
            TabIndex        =   151
            Top             =   2345
            Width           =   400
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
            Left            =   -69450
            MaxLength       =   1
            TabIndex        =   149
            Top             =   2060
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   175
            ToolTipText     =   "Desconto Dedutível na Base de Calculo Contábil das GEMS"
            Top             =   1815
            Width           =   235
         End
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
            Left            =   -66530
            MaxLength       =   1
            TabIndex        =   177
            ToolTipText     =   "Desconto Dedutível apenas na Duplicata (Contas a Pagar)"
            Top             =   2100
            Width           =   235
         End
         Begin VB.TextBox TxtFiscalVista 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   86
            Top             =   3240
            Width           =   500
         End
         Begin VB.TextBox TxtIss 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   83
            Top             =   2910
            Width           =   500
         End
         Begin VB.TextBox TxtIrrf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   80
            Top             =   2580
            Width           =   500
         End
         Begin VB.TextBox TxtIpi 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   77
            Top             =   2250
            Width           =   500
         End
         Begin VB.TextBox TxtCofins 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   74
            Top             =   1920
            Width           =   500
         End
         Begin VB.TextBox TxtPis 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   71
            Top             =   1590
            Width           =   500
         End
         Begin VB.TextBox TxtIcms 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   3
            TabIndex        =   68
            Top             =   1260
            Width           =   500
         End
         Begin VB.TextBox TxtCfop 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73200
            MaxLength       =   4
            TabIndex        =   62
            ToolTipText     =   "E/S  123   ou  X  000"
            Top             =   600
            Width           =   525
         End
         Begin VB.TextBox TxtCfopES 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73500
            MaxLength       =   4
            TabIndex        =   61
            ToolTipText     =   "E/S  123   ou  X  000"
            Top             =   600
            Width           =   285
         End
         Begin VB.TextBox TxtCfopSt 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   -73200
            MaxLength       =   4
            TabIndex        =   65
            ToolTipText     =   "E/S  123   ou  X  000"
            Top             =   930
            Width           =   525
         End
         Begin VB.TextBox TxtCf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   7
            TabIndex        =   26
            Top             =   1850
            Width           =   907
         End
         Begin VB.TextBox TxtCredite 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   13
            TabIndex        =   23
            Top             =   1500
            Width           =   1371
         End
         Begin VB.TextBox TxtDebite 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1500
            MaxLength       =   13
            TabIndex        =   20
            Top             =   1150
            Width           =   1371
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
            Left            =   1500
            MaxLength       =   1
            TabIndex        =   9
            ToolTipText     =   "Marcar para que seja Calculado dados Contabéis e Fiscais"
            Top             =   450
            Width           =   235
         End
         Begin VB.TextBox TxtCC 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   5
            TabIndex        =   29
            Top             =   2200
            Width           =   907
         End
         Begin VB.TextBox TxtGrupo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   3
            TabIndex        =   17
            Top             =   800
            Width           =   500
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
            Left            =   2760
            MaxLength       =   2
            TabIndex        =   11
            ToolTipText     =   "Use apenas ( TR / IS / ST / OU )"
            Top             =   450
            Width           =   500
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
            Left            =   5600
            MaxLength       =   1
            TabIndex        =   15
            Top             =   450
            Width           =   285
         End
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
            Left            =   4305
            MaxLength       =   1
            TabIndex        =   13
            Top             =   450
            Width           =   285
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   1005
            Left            =   -68130
            TabIndex        =   91
            Top             =   360
            Width           =   2745
            _Version        =   65536
            _ExtentX        =   4842
            _ExtentY        =   1773
            _StockProps     =   14
            Caption         =   "TIPO FATURAMENTO"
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
            Begin VB.TextBox TxtFaturarEntSai 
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
               Height          =   285
               Left            =   2220
               MaxLength       =   1
               TabIndex        =   207
               Top             =   270
               Width           =   235
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "(E)ntrada      (S)aída"
               Height          =   210
               Left            =   360
               TabIndex        =   92
               Top             =   300
               Width           =   1470
            End
            Begin VB.Label Label21 
               Caption         =   "Caso não haja nenhum check o PEDIDO aceitará qualquer evento"
               ForeColor       =   &H000000FF&
               Height          =   435
               Left            =   180
               TabIndex        =   93
               Top             =   540
               Width           =   2475
            End
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            Caption         =   "&Entrada a Custo Médio :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   168
            Top             =   930
            Width           =   1710
         End
         Begin VB.Label Label35 
            AutoSize        =   -1  'True
            Caption         =   "Transporte :"
            Height          =   210
            Left            =   -74790
            TabIndex        =   191
            Top             =   1245
            Width           =   885
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "Energia Elétrica/Agua/Gaz:"
            Height          =   210
            Left            =   -74790
            TabIndex        =   189
            Top             =   960
            Width           =   1935
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "&Telecomunicações :"
            Height          =   210
            Left            =   -74790
            TabIndex        =   193
            Top             =   1530
            Width           =   1440
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "&Ajusta Preços na Gems:"
            Height          =   210
            Left            =   -71500
            TabIndex        =   162
            Top             =   4050
            Width           =   1755
         End
         Begin VB.Label LblHistorico 
            Caption         =   "&Histórico Contábilidade :"
            Height          =   480
            Left            =   195
            TabIndex        =   31
            Top             =   2520
            Width           =   1185
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "&Analisar Estoque Faturam:"
            Height          =   210
            Left            =   -71500
            TabIndex        =   160
            Top             =   3780
            Width           =   1905
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "&Financeiro/Recbtos Futuros :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   131
            Top             =   4050
            Width           =   2085
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "&Financeiro/Pagtos Futuros. :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   129
            Top             =   3765
            Width           =   2025
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "&Fech.Caixa-Estorno Vale :"
            Height          =   210
            Left            =   -71505
            TabIndex        =   141
            Top             =   1205
            Width           =   1890
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "&Bonificação/Ajustar CM :"
            Height          =   210
            Index           =   2
            Left            =   -68550
            TabIndex        =   186
            Top             =   3525
            Width           =   1785
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "&Fech.Caixa-Tr.Banco :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   138
            Top             =   920
            Width           =   1620
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "&Fech.Caixa-A Receber :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   136
            Top             =   635
            Width           =   1740
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "&Faturamento a Custo Final :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   166
            Top             =   635
            Width           =   1965
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "&Juros/Desc no  Pagar :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   178
            Top             =   2385
            Width           =   1650
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "&Bloq.Compra Base Pedido:"
            Height          =   210
            Index           =   1
            Left            =   -68550
            TabIndex        =   184
            Top             =   3240
            Width           =   1905
         End
         Begin VB.Label LblTipoPagamentoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   90
            Top             =   3570
            Width           =   3900
         End
         Begin VB.Label Lbls 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo Pagamento:"
            Height          =   210
            Index           =   4
            Left            =   -74790
            TabIndex        =   88
            Top             =   3570
            Width           =   1185
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "&Fechamento de Caixa :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   133
            Top             =   350
            Width           =   1650
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "&Comissão Remessa :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   122
            Top             =   2915
            Width           =   1515
         End
         Begin VB.Label LblOutra_5 
            AutoSize        =   -1  'True
            Caption         =   "&Embalagem Unitaria :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   182
            Top             =   2955
            Width           =   1485
         End
         Begin VB.Label LblOutra_4 
            AutoSize        =   -1  'True
            Caption         =   "&Razao Auxiliar :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   180
            Top             =   2670
            Width           =   1140
         End
         Begin VB.Label LblOutra_3 
            AutoSize        =   -1  'True
            Caption         =   "Desconto Permitido :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   172
            Top             =   1530
            Width           =   1470
         End
         Begin VB.Label LblOutra_2 
            AutoSize        =   -1  'True
            Caption         =   "&Faturamento Pr. Venda :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   164
            Top             =   350
            Width           =   1755
         End
         Begin VB.Label LblOutra_1 
            AutoSize        =   -1  'True
            Caption         =   "% Sobre Pr.Venda/Custo:"
            Height          =   210
            Left            =   -68550
            TabIndex        =   170
            Top             =   1245
            Width           =   1860
         End
         Begin VB.Label LblEstoqueoutraentrada 
            AutoSize        =   -1  'True
            Caption         =   "&Estoque Outras Entrada :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   158
            Top             =   3485
            Width           =   1815
         End
         Begin VB.Label LblEstoqueoutrasaida 
            AutoSize        =   -1  'True
            Caption         =   "&Estoque Outras Saida :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   156
            Top             =   3200
            Width           =   1665
         End
         Begin VB.Label LblEstoqueentrada 
            AutoSize        =   -1  'True
            Caption         =   "&Estoque Entrada :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   154
            Top             =   2915
            Width           =   1275
         End
         Begin VB.Label LblEstoquesaida 
            AutoSize        =   -1  'True
            Caption         =   "&Estoque Saida :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   152
            Top             =   2630
            Width           =   1125
         End
         Begin VB.Label LblFinanceiro 
            AutoSize        =   -1  'True
            Caption         =   "&Financeiro :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   127
            Top             =   3485
            Width           =   840
         End
         Begin VB.Label LblReceber 
            AutoSize        =   -1  'True
            Caption         =   "&Receber :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   124
            Top             =   3200
            Width           =   705
         End
         Begin VB.Label LblComissao 
            AutoSize        =   -1  'True
            Caption         =   "&Comissão :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   120
            Top             =   2630
            Width           =   795
         End
         Begin VB.Label LblPrazo 
            AutoSize        =   -1  'True
            Caption         =   "&Prazo :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   118
            Top             =   2345
            Width           =   510
         End
         Begin VB.Label LblVista 
            AutoSize        =   -1  'True
            Caption         =   "&Vista :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   116
            Top             =   2060
            Width           =   465
         End
         Begin VB.Label LblCusto 
            AutoSize        =   -1  'True
            Caption         =   "&Custo :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   114
            Top             =   1775
            Width           =   510
         End
         Begin VB.Label LblLivrosm3 
            AutoSize        =   -1  'True
            Caption         =   "&Livros Modelo 3 :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   112
            Top             =   1490
            Width           =   1230
         End
         Begin VB.Label LblLivrosps 
            AutoSize        =   -1  'True
            Caption         =   "&Livros P.Serviço :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   110
            Top             =   1205
            Width           =   1275
         End
         Begin VB.Label LblLivrosdip 
            AutoSize        =   -1  'True
            Caption         =   "&Livros Dip :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   108
            Top             =   920
            Width           =   810
         End
         Begin VB.Label LblLivrosipi 
            AutoSize        =   -1  'True
            Caption         =   "&Livros Ipi :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   106
            Top             =   635
            Width           =   735
         End
         Begin VB.Label LblLivroicms 
            AutoSize        =   -1  'True
            Caption         =   "&Livros Icms :"
            Height          =   210
            Left            =   -74850
            TabIndex        =   104
            Top             =   350
            Width           =   915
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Pagar:"
            Height          =   210
            Left            =   -71500
            TabIndex        =   144
            Top             =   1490
            Width           =   465
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&Devolução :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   146
            Top             =   1775
            Width           =   855
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "&Fidelidade :"
            Height          =   210
            Index           =   0
            Left            =   -71500
            TabIndex        =   148
            Top             =   2060
            Width           =   810
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Documento Espécie :"
            Height          =   210
            Left            =   -71500
            TabIndex        =   150
            Top             =   2345
            Width           =   1515
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Desc.Dedutível Contabil :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   174
            Top             =   1815
            Width           =   1785
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Desc.no Contas a Pagar :"
            Height          =   210
            Left            =   -68550
            TabIndex        =   176
            Top             =   2100
            Width           =   1845
         End
         Begin VB.Label Lblss 
            AutoSize        =   -1  'True
            Caption         =   "&Fornec.Especiais:"
            Height          =   210
            Index           =   1
            Left            =   -74805
            TabIndex        =   85
            Top             =   3240
            Width           =   1290
         End
         Begin VB.Label LblFiscalVistaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   87
            Top             =   3240
            Width           =   3900
         End
         Begin VB.Label LblIss 
            AutoSize        =   -1  'True
            Caption         =   "&Iss :"
            Height          =   210
            Index           =   0
            Left            =   -74805
            TabIndex        =   82
            Top             =   2910
            Width           =   390
         End
         Begin VB.Label LblIrrf 
            AutoSize        =   -1  'True
            Caption         =   "&Irrf :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   79
            Top             =   2580
            Width           =   300
         End
         Begin VB.Label LblIpi 
            AutoSize        =   -1  'True
            Caption         =   "&Ipi :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   76
            Top             =   2250
            Width           =   240
         End
         Begin VB.Label LblCofins 
            AutoSize        =   -1  'True
            Caption         =   "&Cofins :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   73
            Top             =   1920
            Width           =   555
         End
         Begin VB.Label LblPis 
            AutoSize        =   -1  'True
            Caption         =   "&Pis :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   70
            Top             =   1590
            Width           =   300
         End
         Begin VB.Label LblIcms 
            AutoSize        =   -1  'True
            Caption         =   "&Icms :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   67
            Top             =   1260
            Width           =   420
         End
         Begin VB.Label LblCfop 
            AutoSize        =   -1  'True
            Caption         =   "&CFOP :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   60
            Top             =   600
            Width           =   495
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
            Left            =   -73500
            TabIndex        =   59
            Top             =   350
            Width           =   1455
         End
         Begin VB.Label LblIcmsDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   69
            Top             =   1260
            Width           =   3900
         End
         Begin VB.Label LblPisDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   72
            Top             =   1590
            Width           =   3900
         End
         Begin VB.Label LblCofinsDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   75
            Top             =   1920
            Width           =   3900
         End
         Begin VB.Label LblIpiDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   78
            Top             =   2250
            Width           =   3900
         End
         Begin VB.Label LblIrrfDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   81
            Top             =   2580
            Width           =   3900
         End
         Begin VB.Label LblIssDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73000
            TabIndex        =   84
            Top             =   2910
            Width           =   3900
         End
         Begin VB.Label LblCfopDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -72660
            TabIndex        =   63
            Top             =   600
            Width           =   3570
         End
         Begin VB.Label LblCfopSTDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -72660
            TabIndex        =   66
            Top             =   930
            Width           =   3570
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "&CFOP-ST :"
            Height          =   210
            Left            =   -74805
            TabIndex        =   64
            Top             =   930
            Width           =   750
         End
         Begin VB.Label LblCf 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Financeira :"
            Height          =   210
            Left            =   195
            TabIndex        =   25
            Top             =   1850
            Width           =   1125
         End
         Begin VB.Label LblCredite 
            AutoSize        =   -1  'True
            Caption         =   "&Credite :"
            Height          =   210
            Left            =   195
            TabIndex        =   22
            Top             =   1500
            Width           =   600
         End
         Begin VB.Label LblDebite 
            AutoSize        =   -1  'True
            Caption         =   "&Debite :"
            Height          =   210
            Left            =   195
            TabIndex        =   19
            Top             =   1150
            Width           =   540
         End
         Begin VB.Label LblContabilidade 
            AutoSize        =   -1  'True
            Caption         =   "&Contabilidade :"
            Height          =   210
            Left            =   195
            TabIndex        =   8
            Top             =   450
            Width           =   1050
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&C.Custo:"
            Height          =   210
            Left            =   195
            TabIndex        =   28
            Top             =   2200
            Width           =   615
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Grupo :"
            Height          =   210
            Left            =   195
            TabIndex        =   16
            Top             =   800
            Width           =   540
         End
         Begin VB.Label LblGrupoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2000
            TabIndex        =   18
            Top             =   800
            Width           =   3880
         End
         Begin VB.Label LblDebiteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2880
            TabIndex        =   21
            Top             =   1150
            Width           =   3000
         End
         Begin VB.Label LblCrediteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2880
            TabIndex        =   24
            Top             =   1500
            Width           =   3000
         End
         Begin VB.Label LblCFDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2400
            TabIndex        =   27
            Top             =   1850
            Width           =   3480
         End
         Begin VB.Label LblCCDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2400
            TabIndex        =   30
            Top             =   2200
            Width           =   3480
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "&Situação :"
            Height          =   210
            Left            =   2010
            TabIndex        =   10
            Top             =   450
            Width           =   720
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "&Sit.Fora Est:"
            Height          =   210
            Left            =   3405
            TabIndex        =   12
            Top             =   450
            Width           =   870
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "&Sit.Frete:"
            Height          =   210
            Left            =   4860
            TabIndex        =   14
            Top             =   450
            Width           =   645
         End
      End
      Begin VB.TextBox TxtVinculo 
         Alignment       =   2  'Center
         Height          =   380
         Left            =   8070
         MaxLength       =   3
         TabIndex        =   6
         Top             =   190
         Width           =   585
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   1000
         MaxLength       =   3
         TabIndex        =   3
         Top             =   200
         Width           =   500
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1490
         MaxLength       =   60
         TabIndex        =   4
         Top             =   200
         Width           =   5730
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   180
         TabIndex        =   195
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
         TabIndex        =   196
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
         TabIndex        =   197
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
         TabIndex        =   198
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
         TabIndex        =   199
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
         TabIndex        =   200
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
         TabIndex        =   201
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
         TabIndex        =   202
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   203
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
         TabIndex        =   206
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
         TabIndex        =   7
         Top             =   190
         Width           =   2280
      End
      Begin VB.Label LblVinculo 
         AutoSize        =   -1  'True
         Caption         =   "&Vínculo :"
         Height          =   210
         Left            =   7320
         TabIndex        =   5
         Top             =   240
         Width           =   630
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   315
         Left            =   300
         TabIndex        =   2
         Top             =   200
         Width           =   585
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   204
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
      TabIndex        =   205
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
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    'ConverteIntegrado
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
    SQL = SQL + " AND   Usuario = " + MSqlStr(Usuariooracle)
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
    TxtCfopST.Enabled = True
    TxtCfopES.Enabled = True
    TxtFaturarEntSai.Enabled = True
    TxtIcms.Enabled = True
    TxtPis.Enabled = True
    TxtCofins.Enabled = True
    TxtIpi.Enabled = True
    TxtIrrf.Enabled = True
    TxtIss.Enabled = True
    TxtFiscalVista.Enabled = True
    TxtTipopagamento.Enabled = True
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
    TxtBonificacaoCM.Enabled = True
    TxtBloqCompra.Enabled = True
    TxtDocumentoEspecie.Enabled = True
    TxtDocumentoEspecieRec.Enabled = True
    TxtEnergiaEletrica.Enabled = True
    TxtTransporte.Enabled = True
    TxtTelecomunicacao.Enabled = True
    FraTipoGems.Enabled = True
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
    TxtCfopST.Enabled = False
    TxtCfopES.Enabled = False
    TxtFaturarEntSai.Enabled = False
    TxtIcms.Enabled = False
    TxtPis.Enabled = False
    TxtCofins.Enabled = False
    TxtIpi.Enabled = False
    TxtIrrf.Enabled = False
    TxtIss.Enabled = False
    TxtFiscalVista.Enabled = False
    TxtTipopagamento.Enabled = False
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
    TxtBonificacaoCM.Enabled = False
    TxtBloqCompra.Enabled = False
    TxtDocumentoEspecie.Enabled = False
    TxtDocumentoEspecieRec.Enabled = False
    TxtEnergiaEletrica.Enabled = False
    TxtTransporte.Enabled = False
    TxtTelecomunicacao.Enabled = False
    FraTipoGems.Enabled = False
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
        TxtCfopST = TblCadTipoMovimentoAux("CfopSt")
    Else
        TxtCfopES = ""
        TxtCfop = ""
        TxtCfopST = ""
    End If
    If Not (IsNull(TblCadTipoMovimentoAux("FaturarEntSai"))) Then TxtFaturarEntSai = TblCadTipoMovimentoAux("FaturarEntSai") Else TxtFaturarEntSai = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Icms"))) Then TxtIcms = TblCadTipoMovimentoAux("Icms") Else TxtIcms = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Pis"))) Then TxtPis = TblCadTipoMovimentoAux("Pis") Else TxtPis = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Cofins"))) Then TxtCofins = TblCadTipoMovimentoAux("Cofins") Else TxtCofins = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Ipi"))) Then TxtIpi = TblCadTipoMovimentoAux("Ipi") Else TxtIpi = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Irrf"))) Then TxtIrrf = TblCadTipoMovimentoAux("Irrf") Else TxtIrrf = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Iss"))) Then TxtIss = TblCadTipoMovimentoAux("Iss") Else TxtIss = ""
    If Not (IsNull(TblCadTipoMovimentoAux("FiscalVista"))) Then TxtFiscalVista = TblCadTipoMovimentoAux("FiscalVista") Else TxtFiscalVista = ""
    If Not (IsNull(TblCadTipoMovimentoAux("TipoPagamento"))) Then TxtTipopagamento = TblCadTipoMovimentoAux("TipoPagamento") Else TxtTipopagamento = ""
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
    If Not (IsNull(TblCadTipoMovimentoAux("BonificacaoCM"))) Then TxtBonificacaoCM = TblCadTipoMovimentoAux("BonificacaoCM") Else TxtBonificacaoCM = ""
    If Not (IsNull(TblCadTipoMovimentoAux("BloqCompra"))) Then TxtBloqCompra = TblCadTipoMovimentoAux("BloqCompra") Else TxtBloqCompra = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DocumentoEspecie"))) Then TxtDocumentoEspecie = TblCadTipoMovimentoAux("DocumentoEspecie") Else TxtDocumentoEspecie = ""
    If Not (IsNull(TblCadTipoMovimentoAux("DocumentoEspecieRec"))) Then TxtDocumentoEspecieRec = TblCadTipoMovimentoAux("DocumentoEspecieRec") Else TxtDocumentoEspecieRec = ""
    If Not (IsNull(TblCadTipoMovimentoAux("TipoGems"))) Then TipoGems = TblCadTipoMovimentoAux("TipoGems") Else TipoGems = "          "
    If Not (IsNull(TblCadTipoMovimentoAux("EnergiaEletrica"))) Then TxtEnergiaEletrica = TblCadTipoMovimentoAux("EnergiaEletrica") Else TxtEnergiaEletrica = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Transporte"))) Then TxtTransporte = TblCadTipoMovimentoAux("Transporte") Else TxtTransporte = ""
    If Not (IsNull(TblCadTipoMovimentoAux("Telecomunicacao"))) Then TxtTelecomunicacao = TblCadTipoMovimentoAux("Telecomunicacao") Else TxtTelecomunicacao = ""
    If TxtCreditoPis = "" Then TxtCreditoCofins = "": TxtCreditoCofinsPer = "0,00": TxtCstPis = ""
    If TxtCreditoCofins = "" Then TxtCreditoPis = "": TxtCreditoPisPer = "0,00": TxtCstCofins = ""
    
    MascTip = "9#,##": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
    MascTip = "9#,##": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
    For A = 1 To 8
        If Mid(TipoGems, A, 1) = "X" Then
            ChkTipo(A).Value = 1
        Else
            ChkTipo(A).Value = 0
        End If
    Next A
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
    DescricaoDecreto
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
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FaturarEntSai": CpoTxt(NCpo) = TxtFaturarEntSai: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CfopSt": CpoTxt(NCpo) = TxtCfopST: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Pis": CpoTxt(NCpo) = TxtPis: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cofins": CpoTxt(NCpo) = TxtCofins: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ipi": CpoTxt(NCpo) = TxtIpi: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Irrf": CpoTxt(NCpo) = TxtIrrf: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Iss": CpoTxt(NCpo) = TxtIss: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FiscalVista": CpoTxt(NCpo) = TxtFiscalVista: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoPagamento": CpoTxt(NCpo) = TxtTipopagamento: CpoMas(NCpo) = "###"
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
    NCpo = NCpo + 1: CpoTmp(NCpo) = "BonificacaoCM": CpoTxt(NCpo) = TxtBonificacaoCM: CpoMas(NCpo) = "A1"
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
    TipoGems = ""
    For A = 1 To 8
        If ChkTipo(A).Value = 1 Then
            TipoGems = TipoGems + "X"
        Else
            TipoGems = TipoGems + CStr(A)
        End If
    Next A
    If TipoGems = "12345678" Then TipoGems = ""
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "A10"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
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
    TxtFaturarEntSai = ""
    TxtCfop = ""
    TxtCfopST = ""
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
    TxtTipopagamento = ""
    LblTipoPagamentoDescricao = ""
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
    TxtBonificacaoCM = ""
    TxtBloqCompra = ""
    TxtDocumentoEspecie = ""
    TxtDocumentoEspecieRec = ""
    TxtEnergiaEletrica = ""
    TxtTransporte = ""
    TxtTelecomunicacao = ""
    LblVinculoDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblIcmsDescricao.Caption = ""
    LblPisDescricao.Caption = ""
    LblCofinsDescricao.Caption = ""
    LblIpiDescricao.Caption = ""
    LblIrrfDescricao.Caption = ""
    LblIssDescricao.Caption = ""
    For A = 1 To 8
        ChkTipo(A).Value = 0
    Next A
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
      If Not (Left(TxtCfopES, 1) = "E" Or Left(TxtCfopES, 1) = "S" Or Left(TxtCfopES, 1) = "X") Then TabNavegacao.Tab = 1: TxtCfopES.SetFocus: Exit Sub
      If TxtCfopST = "" Then TabNavegacao.Tab = 1: TxtCfop = Mid(TxtCfop, 2)
      If TxtCodigo = "" Then TabNavegacao.Tab = 0: TxtCodigo.SetFocus: Exit Sub
      If TxtGrupo = "" Then TabNavegacao.Tab = 0: TxtGrupo.SetFocus: Exit Sub
      If TxtNome = "" Then TabNavegacao.Tab = 0: TxtNome.SetFocus: Exit Sub
      If TxtVinculo = "" Then TabNavegacao.Tab = 0: TxtVinculo.SetFocus: Exit Sub
    ' If CaixaEstorno = "" Then TabNavegacao.Tab = 2:TxtCaixaEstorno.SetFocus: Exit Sub
    ' If CaixaTransfBcoDef = "" Then TabNavegacao.Tab = 2:TxtCaixaTransfBcoDef.SetFocus: Exit Sub
    ' If CaixaTransfDif = "" Then TabNavegacao.Tab = 2:TxtCaixaTransfDif.SetFocus: Exit Sub
    ' If Not (Left(TxtFaturarEntSai, 1) = "E" Or Left(TxtFaturarEntSai, 1) = "S" Or Left(TxtFaturarEntSai, 1) = "X") Then TabNavegacao.Tab = 2:TxtFaturarEntSai.SetFocus: Exit Sub
    ' If TxtBloqCompra = "" Then TabNavegacao.Tab = 2:TxtBloqCompra.SetFocus: Exit Sub
    ' If TxtBonificacao = "" Then TabNavegacao.Tab = 2:TxtBonificacao.SetFocus: Exit Sub
    ' If TxtBonificacaoCM = "" Then TabNavegacao.Tab = 2:TxtBonificacaoCM.SetFocus: Exit Sub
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
    ' If TxtFaturarEntSai = "" Then TabNavegacao.Tab = 1:TxtFaturarEntSai.SetFocus: Exit Sub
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
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + Usuariooracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadTipoMovimento.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadTipoMovimento"
        Imprimir.Action = 1
        Screen.MousePointer = 0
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSituacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub TxtSituacao_LostFocus()
    If Not (TxtSituacao = "" Or TxtSituacao = "TR" Or TxtSituacao = "ST" Or TxtSituacao = "IS" Or TxtSituacao = "OU") Then
        MsgBox "Invalido !!!  Use apenas TR / ST / IS / OU", vbExclamation, "Atenção !!!"
        TxtSituacao.SetFocus
    End If
    TxtSituacao.BackColor = &H80000005
End Sub
Private Sub TxtSituacaoFe_DblClick()
    If Trim(TxtSituacaoFe) = "" Then TxtSituacaoFe = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtSituacaoFe) = "X" Then TxtSituacaoFe = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSituacaoFE_GotFocus()
    TxtSituacaoFe.SelStart = 0
    TxtSituacaoFe.SelLength = Len(TxtSituacaoFe)
    TxtSituacaoFe.BackColor = &H80000016
End Sub
Private Sub TxtSituacaoFE_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSituacaoFE_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtSituacaoFe_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSituacaoFE_LostFocus()
    TxtSituacaoFe.BackColor = &H80000005
End Sub
Private Sub TxtSituacaoFt_DblClick()
    If Trim(TxtSituacaoFt) = "" Then TxtSituacaoFt = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtSituacaoFt) = "X" Then TxtSituacaoFt = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSituacaoFt_GotFocus()
    TxtSituacaoFt.SelStart = 0
    TxtSituacaoFt.SelLength = Len(TxtSituacaoFt)
    TxtSituacaoFt.BackColor = &H80000016
End Sub
Private Sub TxtSituacaoFt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSituacaoFt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
    If Trim(TxtContabilidade) = "" Then TxtContabilidade = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtContabilidade) = "X" Then TxtContabilidade = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtContabilidade_GotFocus()
    TxtContabilidade.SelStart = 0
    TxtContabilidade.SelLength = Len(TxtContabilidade)
    TxtContabilidade.BackColor = &H80000016
End Sub
Private Sub TxtContabilidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtContabilidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If Trim(TxtDCDefault) = "" Then TxtDCDefault = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDCDefault) = "X" Then TxtDCDefault = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDCDefault_GotFocus()
    TxtDCDefault.SelStart = 0
    TxtDCDefault.SelLength = Len(TxtDCDefault)
    TxtDCDefault.BackColor = &H80000016
End Sub
Private Sub TxtDCDefault_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDCDefault_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDCDefault_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDCDefault_LostFocus()
    TxtDCDefault.BackColor = &H80000005
End Sub
Private Sub TxtIncidentePisCofins_DblClick()
    If Trim(TxtIncidentePisCofins) = "" Then TxtIncidentePisCofins = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtIncidentePisCofins) = "X" Then TxtIncidentePisCofins = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtIncidentePisCofins_GotFocus()
    TxtIncidentePisCofins.SelStart = 0
    TxtIncidentePisCofins.SelLength = Len(TxtIncidentePisCofins)
    TxtIncidentePisCofins.BackColor = &H80000016
End Sub
Private Sub TxtIncidentePisCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIncidentePisCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtIncidentePisCofins_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIncidentePisCofins_LostFocus()
    TxtIncidentePisCofins.BackColor = &H80000005
End Sub
Private Sub TxtConcatenaDeb_DblClick()
    If Trim(TxtConcatenaDeb) = "" Then TxtConcatenaDeb = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtConcatenaDeb) = "X" Then TxtConcatenaDeb = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConcatenaDeb_GotFocus()
    TxtConcatenaDeb.SelStart = 0
    TxtConcatenaDeb.SelLength = Len(TxtConcatenaDeb)
    TxtConcatenaDeb.BackColor = &H80000016
End Sub
Private Sub TxtConcatenaDeb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConcatenaDeb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If Trim(TxtConcatenaCre) = "" Then TxtConcatenaCre = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtConcatenaCre) = "X" Then TxtConcatenaCre = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConcatenaCre_GotFocus()
    TxtConcatenaCre.SelStart = 0
    TxtConcatenaCre.SelLength = Len(TxtConcatenaCre)
    TxtConcatenaCre.BackColor = &H80000016
End Sub
Private Sub TxtConcatenaCre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConcatenaCre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCreditoPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCstPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCreditoCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCstCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
End Sub
Private Sub TxtFaturarEntSai_GotFocus()
    TxtFaturarEntSai.SelStart = 0
    TxtFaturarEntSai.SelLength = Len(TxtFaturarEntSai)
    TxtFaturarEntSai.BackColor = &H80000016
End Sub
Private Sub TxtFaturarEntSai_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFaturarEntSai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaturarEntSai_LostFocus()
    TxtFaturarEntSai.BackColor = &H80000005
    If Not (TxtFaturarEntSai = "E" Or TxtFaturarEntSai = "S") Then TxtFaturarEntSai = ""
End Sub
Private Sub TxtCfopES_GotFocus()
    TxtCfopES.SelStart = 0
    TxtCfopES.SelLength = Len(TxtCfopES)
    TxtCfopES.BackColor = &H80000016
End Sub
Private Sub TxtCfopES_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCfopES_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfopES_LostFocus()
    TxtCfopES.BackColor = &H80000005
    If TxtCfopES = "X" Then
        TxtCfop = "000": DescricaoLivCfop
        TxtCfopST = "000": DescricaoLivCfopSt
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    TxtCfopST.SelStart = 0
    TxtCfopST.SelLength = Len(TxtCfopST)
    TxtCfopST.BackColor = &H80000016
End Sub
Private Sub TxtCfopSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfopST = ""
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfopSt_LostFocus()
    MensStatusBar ""
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtCfopST: Mascara: TxtCfopST = MascRet
    TxtCfopST.BackColor = &H80000005
    DescricaoLivCfopSt
End Sub
Private Sub DescricaoLivCfopSt()
    If TxtCfopST = "" Then LblCfopSTDescricao.Caption = "": Exit Sub
    If Len(TxtCfopST) > 3 Then TxtCfopST = Right(TxtCfopST, 3)
    If TxtCfopES = "E" Then
        CodigoCfopSt = "1" + TxtCfopST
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
        CodigoCfopSt = "5" + TxtCfopST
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
        CodigoCfopSt = "1" + TxtCfopST
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblCfopSTDescricao.Caption = TblCons("Nome")
        Else
            LblCfopSTDescricao.Caption = ""
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        CodigoCfopSt = "5" + TxtCfopST
        SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(CodigoCfopSt)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblIcmsDescricao.Caption = LblIcmsDescricao.Caption + " " + TblCons("Nome")
        End If
        Set TblCons = Nothing
    End If
    If TxtCfopST = "000" Then
        CodigoCfopSt = "0" + TxtCfopST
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    TxtTipopagamento.SelStart = 0
    TxtTipopagamento.SelLength = Len(TxtTipopagamento)
    TxtTipopagamento.BackColor = &H80000016
End Sub
Private Sub TxtTipopagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipopagamento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipopagamento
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":: TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipopagamento_LostFocus()
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtTipopagamento: Mascara: TxtTipopagamento = MascRet
    TxtTipopagamento.BackColor = &H80000005
    DescricaoTipopagamento
End Sub
Private Sub DescricaoTipopagamento()
    If TxtTipopagamento = "" Then LblTipoPagamentoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipopagamento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoPagamentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoPagamentoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtTipopagamento <> "" Then
                MsgBox "Não Cadastrado Tipo de Pagamento", vbExclamation, "Atenção !!!"
                TxtTipopagamento = ""
                TxtTipopagamento.SetFocus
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDecreto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":: TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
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
    If Trim(TxtLivrosipi) = "" Then TxtLivrosipi = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLivrosipi) = "X" Then TxtLivrosipi = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosipi_GotFocus()
    TxtLivrosipi.SelStart = 0
    TxtLivrosipi.SelLength = Len(TxtLivrosipi)
    TxtLivrosipi.BackColor = &H80000016
End Sub
Private Sub TxtLivrosipi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivrosipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosipi_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosipi_LostFocus()
    TxtLivrosipi.BackColor = &H80000005
End Sub
Private Sub TxtLivrosdip_DblClick()
    If Trim(TxtLivrosdip) = "" Then TxtLivrosdip = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLivrosdip) = "X" Then TxtLivrosdip = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosdip_GotFocus()
    TxtLivrosdip.SelStart = 0
    TxtLivrosdip.SelLength = Len(TxtLivrosdip)
    TxtLivrosdip.BackColor = &H80000016
End Sub
Private Sub TxtLivrosdip_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivrosdip_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosdip_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosdip_LostFocus()
    TxtLivrosdip.BackColor = &H80000005
End Sub
Private Sub TxtLivrosps_DblClick()
    If Trim(TxtLivrosps) = "" Then TxtLivrosps = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLivrosps) = "X" Then TxtLivrosps = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosps_GotFocus()
    TxtLivrosps.SelStart = 0
    TxtLivrosps.SelLength = Len(TxtLivrosps)
    TxtLivrosps.BackColor = &H80000016
End Sub
Private Sub TxtLivrosps_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivrosps_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosps_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosps_LostFocus()
    TxtLivrosps.BackColor = &H80000005
End Sub
Private Sub TxtLivrosm3_DblClick()
    If Trim(TxtLivrosm3) = "" Then TxtLivrosm3 = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLivrosm3) = "X" Then TxtLivrosm3 = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosm3_GotFocus()
    TxtLivrosm3.SelStart = 0
    TxtLivrosm3.SelLength = Len(TxtLivrosm3)
    TxtLivrosm3.BackColor = &H80000016
End Sub
Private Sub TxtLivrosm3_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivrosm3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosm3_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosm3_LostFocus()
    TxtLivrosm3.BackColor = &H80000005
End Sub
Private Sub TxtCusto_DblClick()
    If Trim(TxtCusto) = "" Then TxtCusto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCusto) = "X" Then TxtCusto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCusto_GotFocus()
    TxtCusto.SelStart = 0
    TxtCusto.SelLength = Len(TxtCusto)
    TxtCusto.BackColor = &H80000016
End Sub
Private Sub TxtCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCusto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCusto_LostFocus()
    TxtCusto.BackColor = &H80000005
End Sub
Private Sub TxtVista_DblClick()
    If Trim(TxtVista) = "" Then TxtVista = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtVista) = "X" Then TxtVista = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtVista_GotFocus()
    TxtVista.SelStart = 0
    TxtVista.SelLength = Len(TxtVista)
    TxtVista.BackColor = &H80000016
End Sub
Private Sub TxtVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtVista_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVista_LostFocus()
    TxtVista.BackColor = &H80000005
End Sub
Private Sub TxtPrazo_DblClick()
    If Trim(TxtPrazo) = "" Then TxtPrazo = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtPrazo) = "X" Then TxtPrazo = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPrazo_GotFocus()
    TxtPrazo.SelStart = 0
    TxtPrazo.SelLength = Len(TxtPrazo)
    TxtPrazo.BackColor = &H80000016
End Sub
Private Sub TxtPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPrazo_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazo_LostFocus()
    TxtPrazo.BackColor = &H80000005
End Sub
Private Sub TxtComissao_DblClick()
    If Trim(TxtComissao) = "" Then TxtComissao = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtComissao) = "X" Then TxtComissao = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComissao_GotFocus()
    TxtComissao.SelStart = 0
    TxtComissao.SelLength = Len(TxtComissao)
    TxtComissao.BackColor = &H80000016
End Sub
Private Sub TxtComissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtComissao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissao_LostFocus()
    TxtComissao.BackColor = &H80000005
End Sub
Private Sub TxtComissaoRemessa_DblClick()
    If Trim(TxtComissaoRemessa) = "" Then TxtComissaoRemessa = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtComissaoRemessa) = "X" Then TxtComissaoRemessa = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComissaoRemessa_GotFocus()
    TxtComissaoRemessa.SelStart = 0
    TxtComissaoRemessa.SelLength = Len(TxtComissaoRemessa)
    TxtComissaoRemessa.BackColor = &H80000016
End Sub
Private Sub TxtComissaoRemessa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComissaoRemessa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtComissaoRemessa_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissaoRemessa_LostFocus()
    TxtComissaoRemessa.BackColor = &H80000005
End Sub
Private Sub TxtReceber_DblClick()
    If Trim(TxtReceber) = "" Then TxtReceber = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtReceber) = "X" Then TxtReceber = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtReceber_GotFocus()
    TxtReceber.SelStart = 0
    TxtReceber.SelLength = Len(TxtReceber)
    TxtReceber.BackColor = &H80000016
End Sub
Private Sub TxtReceber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReceber_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtReceber_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReceber_LostFocus()
    TxtReceber.BackColor = &H80000005
End Sub
Private Sub TxtFinanceiro_DblClick()
    If Trim(TxtFinanceiro) = "" Then TxtFinanceiro = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtFinanceiro) = "X" Then TxtFinanceiro = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFinanceiro_GotFocus()
    TxtFinanceiro.SelStart = 0
    TxtFinanceiro.SelLength = Len(TxtFinanceiro)
    TxtFinanceiro.BackColor = &H80000016
End Sub
Private Sub TxtFinanceiro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinanceiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFinanceiro_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinanceiro_LostFocus()
    TxtFinanceiro.BackColor = &H80000005
End Sub
Private Sub TxtCxPgto_DblClick()
    If Trim(TxtCxPgto) = "" Then TxtCxPgto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCxPgto) = "X" Then TxtCxPgto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCxPgto_GotFocus()
    TxtCxPgto.SelStart = 0
    TxtCxPgto.SelLength = Len(TxtCxPgto)
    TxtCxPgto.BackColor = &H80000016
End Sub
Private Sub TxtCxPgto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCxPgto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCxPgto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCxPgto_LostFocus()
    TxtCxPgto.BackColor = &H80000005
End Sub
Private Sub TxtCxRecbto_DblClick()
    If Trim(TxtCxRecbto) = "" Then TxtCxRecbto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCxRecbto) = "X" Then TxtCxRecbto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCxRecbto_GotFocus()
    TxtCxRecbto.SelStart = 0
    TxtCxRecbto.SelLength = Len(TxtCxRecbto)
    TxtCxRecbto.BackColor = &H80000016
End Sub
Private Sub TxtCxRecbto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCxRecbto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCxRecbto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCxRecbto_LostFocus()
    TxtCxRecbto.BackColor = &H80000005
End Sub
Private Sub TxtCaixa_DblClick()
    If Trim(TxtCaixa) = "" Then TxtCaixa = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCaixa) = "X" Then TxtCaixa = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixa_GotFocus()
    TxtCaixa.SelStart = 0
    TxtCaixa.SelLength = Len(TxtCaixa)
    TxtCaixa.BackColor = &H80000016
End Sub
Private Sub TxtCaixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaPosNeg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("E") Or KeyAscii = Asc("S")) Then KeyAscii = 0: TxtCaixaPosNeg = "": Exit Sub
End Sub
Private Sub TxtCaixaPosNeg_LostFocus()
    TxtCaixaPosNeg.BackColor = &H80000005
End Sub
Private Sub TxtCaixaReceber_DblClick()
    If Trim(TxtCaixaReceber) = "" Then TxtCaixaReceber = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCaixaReceber) = "X" Then TxtCaixaReceber = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaReceber_GotFocus()
    TxtCaixaReceber.SelStart = 0
    TxtCaixaReceber.SelLength = Len(TxtCaixaReceber)
    TxtCaixaReceber.BackColor = &H80000016
End Sub
Private Sub TxtCaixaReceber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaReceber_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaReceber_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaReceber_LostFocus()
    TxtCaixaReceber.BackColor = &H80000005
End Sub
Private Sub TxtCaixaTransfBco_DblClick()
    If Trim(TxtCaixaTransfBco) = "" Then TxtCaixaTransfBco = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCaixaTransfBco) = "X" Then TxtCaixaTransfBco = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaTransfBco_GotFocus()
    TxtCaixaTransfBco.SelStart = 0
    TxtCaixaTransfBco.SelLength = Len(TxtCaixaTransfBco)
    TxtCaixaTransfBco.BackColor = &H80000016
End Sub
Private Sub TxtCaixaTransfBco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfBco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfBcoDef_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If Trim(TxtCaixaTransfDif) = "" Then TxtCaixaTransfDif = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCaixaTransfDif) = "X" Then TxtCaixaTransfDif = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaTransfDif_GotFocus()
    TxtCaixaTransfDif.SelStart = 0
    TxtCaixaTransfDif.SelLength = Len(TxtCaixaTransfDif)
    TxtCaixaTransfDif.BackColor = &H80000016
End Sub
Private Sub TxtCaixaTransfDif_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaTransfDif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaTransfDif_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaTransfDif_LostFocus()
    TxtCaixaTransfDif.BackColor = &H80000005
End Sub
Private Sub TxtCaixaEstorno_DblClick()
    If Trim(TxtCaixaEstorno) = "" Then TxtCaixaEstorno = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCaixaEstorno) = "X" Then TxtCaixaEstorno = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaixaEstorno_GotFocus()
    TxtCaixaEstorno.SelStart = 0
    TxtCaixaEstorno.SelLength = Len(TxtCaixaEstorno)
    TxtCaixaEstorno.BackColor = &H80000016
End Sub
Private Sub TxtCaixaEstorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaixaEstorno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCaixaEstorno_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCaixaEstorno_LostFocus()
    TxtCaixaEstorno.BackColor = &H80000005
End Sub
Private Sub TxtEstoquesaida_DblClick()
    If Trim(TxtEstoquesaida) = "" Then TxtEstoquesaida = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstoquesaida) = "X" Then TxtEstoquesaida = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoquesaida_GotFocus()
    TxtEstoquesaida.SelStart = 0
    TxtEstoquesaida.SelLength = Len(TxtEstoquesaida)
    TxtEstoquesaida.BackColor = &H80000016
End Sub
Private Sub TxtEstoquesaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoquesaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoquesaida_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoquesaida_LostFocus()
    TxtEstoquesaida.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueentrada_DblClick()
    If Trim(TxtEstoqueentrada) = "" Then TxtEstoqueentrada = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueentrada) = "X" Then TxtEstoqueentrada = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueentrada_GotFocus()
    TxtEstoqueentrada.SelStart = 0
    TxtEstoqueentrada.SelLength = Len(TxtEstoqueentrada)
    TxtEstoqueentrada.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueentrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoqueentrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueentrada_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueentrada_LostFocus()
    TxtEstoqueentrada.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueSaidaDv_DblClick()
    If Trim(TxtEstoqueSaidaDv) = "" Then TxtEstoqueSaidaDv = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueSaidaDv) = "X" Then TxtEstoqueSaidaDv = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueSaidaDv_GotFocus()
    TxtEstoqueSaidaDv.SelStart = 0
    TxtEstoqueSaidaDv.SelLength = Len(TxtEstoqueSaidaDv)
    TxtEstoqueSaidaDv.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueSaidaDv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoqueSaidaDv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueSaidaDv_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueSaidaDv_LostFocus()
    TxtEstoqueSaidaDv.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueEntradaDv_DblClick()
    If Trim(TxtEstoqueEntradaDv) = "" Then TxtEstoqueEntradaDv = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueEntradaDv) = "X" Then TxtEstoqueEntradaDv = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueEntradaDv_GotFocus()
    TxtEstoqueEntradaDv.SelStart = 0
    TxtEstoqueEntradaDv.SelLength = Len(TxtEstoqueEntradaDv)
    TxtEstoqueEntradaDv.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueEntradaDv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoqueEntradaDv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueEntradaDv_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueEntradaDv_LostFocus()
    TxtEstoqueEntradaDv.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueFat_DblClick()
    If Trim(TxtEstoqueFat) = "" Then TxtEstoqueFat = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstoqueFat) = "X" Then TxtEstoqueFat = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueFat_GotFocus()
    TxtEstoqueFat.SelStart = 0
    TxtEstoqueFat.SelLength = Len(TxtEstoqueFat)
    TxtEstoqueFat.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueFat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoqueFat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstoqueFat_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoqueFat_LostFocus()
    TxtEstoqueFat.BackColor = &H80000005
End Sub
Private Sub TxtAjustaPrecoGems_DblClick()
    If Trim(TxtAjustaPrecoGems) = "" Then TxtAjustaPrecoGems = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtAjustaPrecoGems) = "X" Then TxtAjustaPrecoGems = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAjustaPrecoGems_GotFocus()
    TxtAjustaPrecoGems.SelStart = 0
    TxtAjustaPrecoGems.SelLength = Len(TxtAjustaPrecoGems)
    TxtAjustaPrecoGems.BackColor = &H80000016
End Sub
Private Sub TxtAjustaPrecoGems_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAjustaPrecoGems_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtAjustaPrecoGems_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAjustaPrecoGems_LostFocus()
    TxtAjustaPrecoGems.BackColor = &H80000005
End Sub
Private Sub TxtFaturaCusto_DblClick()
    If Trim(TxtFaturaCusto) = "" Then TxtFaturaCusto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtFaturaCusto) = "X" Then TxtFaturaCusto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFaturaCusto_GotFocus()
    TxtFaturaCusto.SelStart = 0
    TxtFaturaCusto.SelLength = Len(TxtFaturaCusto)
    TxtFaturaCusto.BackColor = &H80000016
End Sub
Private Sub TxtFaturaCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFaturaCusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFaturaCusto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaturaCusto_LostFocus()
    TxtFaturaCusto.BackColor = &H80000005
End Sub
Private Sub TxtEntradaCm_DblClick()
    If Trim(TxtEntradaCm) = "" Then TxtEntradaCm = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEntradaCm) = "X" Then TxtEntradaCm = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEntradaCm_GotFocus()
    TxtEntradaCm.SelStart = 0
    TxtEntradaCm.SelLength = Len(TxtEntradaCm)
    TxtEntradaCm.BackColor = &H80000016
End Sub
Private Sub TxtEntradaCm_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntradaCm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutra_1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_1_LostFocus()
    MascTip = "99#,###": MascCpo = TxtOutra_1: Mascara: TxtOutra_1 = MascRet
    TxtOutra_1.BackColor = &H80000005
End Sub
Private Sub TxtOutra_2_DblClick()
    If Trim(TxtOutra_2) = "" Then TxtOutra_2 = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOutra_2) = "X" Then TxtOutra_2 = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_2_GotFocus()
    TxtOutra_2.SelStart = 0
    TxtOutra_2.SelLength = Len(TxtOutra_2)
    TxtOutra_2.BackColor = &H80000016
End Sub
Private Sub TxtOutra_2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutra_2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_2_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_2_LostFocus()
    TxtOutra_2.BackColor = &H80000005
End Sub
Private Sub TxtOutra_3_DblClick()
    If Trim(TxtOutra_3) = "" Then TxtOutra_3 = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOutra_3) = "X" Then TxtOutra_3 = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_3_GotFocus()
    TxtOutra_3.SelStart = 0
    TxtOutra_3.SelLength = Len(TxtOutra_3)
    TxtOutra_3.BackColor = &H80000016
End Sub
Private Sub TxtOutra_3_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutra_3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_3_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_3_LostFocus()
    TxtOutra_3.BackColor = &H80000005
    If TxtOutra_3 = "" Then TxtDescDedut = "": TxtDescDedutDupl = ""
End Sub
Private Sub TxtDescDedut_DblClick()
    If Trim(TxtDescDedut) = "" Then TxtDescDedut = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDescDedut) = "X" Then TxtDescDedut = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDescDedut_GotFocus()
    TxtDescDedut.SelStart = 0
    TxtDescDedut.SelLength = Len(TxtDescDedut)
    TxtDescDedut.BackColor = &H80000016
End Sub
Private Sub TxtDescDedut_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescDedut_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDescDedut_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescDedut_LostFocus()
    TxtDescDedut.BackColor = &H80000005
    If TxtOutra_3 = "" Then TxtDescDedut = "": TxtDescDedutDupl = ""
End Sub
Private Sub TxtDescDedutDupl_DblClick()
    If Trim(TxtDescDedutDupl) = "" Then TxtDescDedutDupl = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDescDedutDupl) = "X" Then TxtDescDedutDupl = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDescDedutDupl_GotFocus()
    TxtDescDedutDupl.SelStart = 0
    TxtDescDedutDupl.SelLength = Len(TxtDescDedutDupl)
    TxtDescDedutDupl.BackColor = &H80000016
End Sub
Private Sub TxtDescDedutDupl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescDedutDupl_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJurDesc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("J") Or KeyAscii = Asc("D")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtJurDesc_LostFocus()
    TxtJurDesc.BackColor = &H80000005
    If Not (TxtJurDesc = "J" Or TxtJurDesc = "D" Or TxtJurDesc = "") Then
        TxtJurDesc.SetFocus
    End If
End Sub
Private Sub TxtOutra_4_DblClick()
    If Trim(TxtOutra_4) = "" Then TxtOutra_4 = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOutra_4) = "X" Then TxtOutra_4 = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOutra_4_GotFocus()
    TxtOutra_4.SelStart = 0
    TxtOutra_4.SelLength = Len(TxtOutra_4)
    TxtOutra_4.BackColor = &H80000016
End Sub
Private Sub TxtOutra_4_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutra_4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOutra_4_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutra_4_LostFocus()
    TxtOutra_4.BackColor = &H80000005
End Sub
Private Sub TxtEmbalagemUnitaria_DblClick()
    If Trim(TxtEmbalagemUnitaria) = "" Then TxtEmbalagemUnitaria = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEmbalagemUnitaria) = "X" Then TxtEmbalagemUnitaria = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEmbalagemUnitaria_GotFocus()
    TxtEmbalagemUnitaria.SelStart = 0
    TxtEmbalagemUnitaria.SelLength = Len(TxtEmbalagemUnitaria)
    TxtEmbalagemUnitaria.BackColor = &H80000016
End Sub
Private Sub TxtEmbalagemUnitaria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmbalagemUnitaria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEmbalagemUnitaria_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmbalagemUnitaria_LostFocus()
    TxtEmbalagemUnitaria.BackColor = &H80000005
End Sub
Private Sub TxtBloqCompra_DblClick()
    If Trim(TxtBloqCompra) = "" Then TxtBloqCompra = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtBloqCompra) = "X" Then TxtBloqCompra = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBloqCompra_GotFocus()
    TxtBloqCompra.SelStart = 0
    TxtBloqCompra.SelLength = Len(TxtBloqCompra)
    TxtBloqCompra.BackColor = &H80000016
End Sub
Private Sub TxtBloqCompra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBloqCompra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtBloqCompra_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBloqCompra_LostFocus()
    TxtBloqCompra.BackColor = &H80000005
End Sub
Private Sub TxtBonificacao_DblClick()
    If Trim(TxtBonificacao) = "" Then TxtBonificacao = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtBonificacao) = "X" Then TxtBonificacao = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBonificacao_GotFocus()
    TxtBonificacao.SelStart = 0
    TxtBonificacao.SelLength = Len(TxtBonificacao)
    TxtBonificacao.BackColor = &H80000016
End Sub
Private Sub TxtBonificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBonificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtBonificacao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBonificacao_LostFocus()
    TxtBonificacao.BackColor = &H80000005
End Sub
Private Sub TxtBonificacaoCMDblClick()
    If Trim(TxtBonificacaoCM) = "" Then TxtBonificacaoCM = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtBonificacaoCM) = "X" Then TxtBonificacaoCM = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBonificacaoCMGotFocus()
    TxtBonificacaoCM.SelStart = 0
    TxtBonificacaoCM.SelLength = Len(TxtBonificacaoCM)
    TxtBonificacaoCM.BackColor = &H80000016
End Sub
Private Sub TxtBonificacaoCMKeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBonificacaoCMKeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtBonificacaoCMDblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBonificacaoCMLostFocus()
    TxtBonificacaoCM.BackColor = &H80000005
End Sub
Private Sub TxtLivrosicms_DblClick()
    If Trim(TxtLivrosIcms) = "" Then TxtLivrosIcms = "X": TxtContabilidade = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLivrosIcms) = "X" Then TxtLivrosIcms = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLivrosicms_GotFocus()
    TxtLivrosIcms.SelStart = 0
    TxtLivrosIcms.SelLength = Len(TxtLivrosIcms)
    TxtLivrosIcms.BackColor = &H80000016
End Sub
Private Sub TxtLivrosicms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLivrosicms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLivrosicms_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLivrosicms_LostFocus()
    TxtLivrosIcms.BackColor = &H80000005
End Sub
Private Sub TxtPagar_DblClick()
    If Trim(TxtPagar) = "" Then TxtPagar = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtPagar) = "X" Then TxtPagar = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPagar_GotFocus()
    TxtPagar.SelStart = 0
    TxtPagar.SelLength = Len(TxtPagar)
    TxtPagar.BackColor = &H80000016
End Sub
Private Sub TxtPagar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPagar_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagar_LostFocus()
    TxtPagar.BackColor = &H80000005
End Sub
Private Sub TxtDevolucao_DblClick()
    If Trim(TxtDevolucao) = "" Then TxtDevolucao = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDevolucao) = "X" Then TxtDevolucao = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDevolucao_GotFocus()
    TxtDevolucao.SelStart = 0
    TxtDevolucao.SelLength = Len(TxtDevolucao)
    TxtDevolucao.BackColor = &H80000016
End Sub
Private Sub TxtDevolucao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDevolucao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDevolucao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDevolucao_LostFocus()
    TxtDevolucao.BackColor = &H80000005
End Sub
Private Sub TxtFidelidade_DblClick()
    If Trim(TxtFidelidade) = "" Then TxtFidelidade = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtFidelidade) = "X" Then TxtFidelidade = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFidelidade_GotFocus()
    TxtFidelidade.SelStart = 0
    TxtFidelidade.SelLength = Len(TxtFidelidade)
    TxtFidelidade.BackColor = &H80000016
End Sub
Private Sub TxtFidelidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFidelidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocumentoEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocumentoEspecieRec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If Trim(TxtEnergiaEletrica) = "" Then TxtEnergiaEletrica = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEnergiaEletrica) = "X" Then TxtEnergiaEletrica = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEnergiaEletrica_GotFocus()
    TxtEnergiaEletrica.SelStart = 0
    TxtEnergiaEletrica.SelLength = Len(TxtEnergiaEletrica)
    TxtEnergiaEletrica.BackColor = &H80000016
End Sub
Private Sub TxtEnergiaEletrica_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEnergiaEletrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEnergiaEletrica_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEnergiaEletrica_LostFocus()
    TxtEnergiaEletrica.BackColor = &H80000005
End Sub
Private Sub TxtTransporte_DblClick()
    If Trim(TxtTransporte) = "" Then TxtTransporte = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtTransporte) = "X" Then TxtTransporte = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTransporte_GotFocus()
    TxtTransporte.SelStart = 0
    TxtTransporte.SelLength = Len(TxtTransporte)
    TxtTransporte.BackColor = &H80000016
End Sub
Private Sub TxtTransporte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTransporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtTransporte_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTransporte_LostFocus()
    TxtTransporte.BackColor = &H80000005
End Sub
Private Sub TxtTelecomunicacao_DblClick()
    If Trim(TxtTelecomunicacao) = "" Then TxtTelecomunicacao = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtTelecomunicacao) = "X" Then TxtTelecomunicacao = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTelecomunicacao_GotFocus()
    TxtTelecomunicacao.SelStart = 0
    TxtTelecomunicacao.SelLength = Len(TxtTelecomunicacao)
    TxtTelecomunicacao.BackColor = &H80000016
End Sub
Private Sub TxtTelecomunicacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTelecomunicacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtTelecomunicacao_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTelecomunicacao_LostFocus()
    TxtTelecomunicacao.BackColor = &H80000005
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub ConverteIntegrado()
    Me.Show: DoEvents
    On Error GoTo Erros
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    Dim CpoTmp(99) As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Tabela = "CadTipoMovimento"
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\TIPO.TXT" For Input As #1
    Titulo = Me.Caption
    NCpo = 0
    While Not (EOF(1))
        Line Input #1, WW
        If Left(WW, 3) = "---" Then GoTo 100
        NCpo = NCpo + 1
        CpoTmp(NCpo) = Trim(Left(WW, 20))
        CpoMas(NCpo) = Trim(Mid(WW, 21))
    Wend
100
    While Not (EOF(1))
        For A = 1 To NCpo
            Line Input #1, CpoTxt(A)
        Next A
        For A = 1 To NCpo
            For B = 1 To Len(CpoTxt(A))
                If Mid(CpoTxt(A), B, 1) = "'" Then Mid(CpoTxt(A), B, 1) = " "
                If Mid(CpoTxt(A), B, 1) = Chr(34) Then Mid(CpoTxt(A), B, 1) = " "
            Next B
        Next A
        For A = 1 To NCpo
            If Len(Trim(CpoTxt(A))) = 0 Then
                CpoTxt(A) = " NULL "
            Else
                CpoTxt(A) = Trim(CpoTxt(A))
            End If
        Next A
        SQL = " INSERT INTO " + Tabela + " (" + Chr(13)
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
        Me.Caption = Titulo + " TIPO : " + CpoTxt(1)
    Wend
    Close #1
    Arquivo.CommitTrans
    Screen.MousePointer = 0
    Me.Caption = Titulo
    Exit Sub
Erros:
    Arquivo.RollbackTrans
    Close #1
    MsgBox "Erro: " + Chr(13) + Err.Description, vbCritical, "Atenção !!!"
    Screen.MousePointer = 0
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
