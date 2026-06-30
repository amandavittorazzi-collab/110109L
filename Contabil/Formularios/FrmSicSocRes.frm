VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmSicSocRes 
   Caption         =   "Cadastro Resumo de Solicitações , Cotações e Gerador de Pedidos"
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
   Icon            =   "FrmSicSocRes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6000
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.CheckBox ChkWebRx 
         Caption         =   "Web RX"
         Enabled         =   0   'False
         Height          =   255
         Left            =   9960
         TabIndex        =   131
         Top             =   150
         Width           =   1035
      End
      Begin VB.CheckBox ChkWebTx 
         Caption         =   "Web TX"
         Enabled         =   0   'False
         Height          =   255
         Left            =   8580
         TabIndex        =   130
         Top             =   150
         Width           =   1035
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   123
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmSicSocRes.frx":030A
      End
      Begin VB.Frame FraTomadaPadrao 
         Height          =   4905
         Left            =   11070
         TabIndex        =   84
         Top             =   1170
         Width           =   11205
         Begin VB.CommandButton CmdTomadaPadraoGravar 
            Caption         =   "Gravar a Tomada Baseado no  Padrão"
            Height          =   885
            Left            =   750
            Picture         =   "FrmSicSocRes.frx":0BE4
            Style           =   1  'Graphical
            TabIndex        =   87
            Top             =   3840
            Width           =   4515
         End
         Begin VB.CommandButton CmdTomadaPadraoSair 
            Caption         =   "Sair sem Gravar"
            Height          =   885
            Left            =   6390
            Picture         =   "FrmSicSocRes.frx":14AE
            Style           =   1  'Graphical
            TabIndex        =   88
            Top             =   3840
            Width           =   4515
         End
         Begin VB.ListBox ListaTomadaPadrao 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2985
            Left            =   250
            Style           =   1  'Checkbox
            TabIndex        =   86
            Top             =   390
            Width           =   10650
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   "  FORNECEDOR                                             CNPJ/CPF             DATA"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   7
            Left            =   250
            TabIndex        =   85
            Top             =   180
            Width           =   10650
         End
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   3600
         Left            =   150
         TabIndex        =   115
         Top             =   780
         Width           =   11025
         _ExtentX        =   19447
         _ExtentY        =   6350
         _Version        =   393216
         Style           =   1
         Tabs            =   7
         TabsPerRow      =   7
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
         TabCaption(0)   =   "Solicitações"
         TabPicture(0)   =   "FrmSicSocRes.frx":17B8
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraItemPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Totalização de Itens"
         TabPicture(1)   =   "FrmSicSocRes.frx":17D4
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "ListaSocRes"
         Tab(1).Control(1)=   "CmdVerTab_1"
         Tab(1).Control(2)=   "LblHead(0)"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "Cotação de Preços"
         TabPicture(2)   =   "FrmSicSocRes.frx":17F0
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraCotacaoPrincipal"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Pré-Pedido"
         TabPicture(3)   =   "FrmSicSocRes.frx":180C
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "ListaSocResDemoPre"
         Tab(3).Control(1)=   "ListaSocResDemo"
         Tab(3).Control(2)=   "CmdVerTab_3"
         Tab(3).Control(3)=   "LblHead(8)"
         Tab(3).Control(4)=   "CmdVencedores"
         Tab(3).Control(5)=   "LblHead(2)"
         Tab(3).Control(6)=   "LblHead(1)"
         Tab(3).ControlCount=   7
         TabCaption(4)   =   "Produtos Comprados"
         TabPicture(4)   =   "FrmSicSocRes.frx":1828
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "CmdVerTab_4"
         Tab(4).Control(1)=   "ListaPrePedido"
         Tab(4).Control(2)=   "ListaPrePedidoItem"
         Tab(4).Control(3)=   "LblHead(4)"
         Tab(4).Control(4)=   "LblHead(3)"
         Tab(4).ControlCount=   5
         TabCaption(5)   =   "Produtos Não Cotados"
         TabPicture(5)   =   "FrmSicSocRes.frx":1844
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "ListaNaoCotado"
         Tab(5).Control(1)=   "LblHead(5)"
         Tab(5).ControlCount=   2
         TabCaption(6)   =   "Fornecedores e Produtos"
         TabPicture(6)   =   "FrmSicSocRes.frx":1860
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "OptOrdem(2)"
         Tab(6).Control(1)=   "OptOrdem(1)"
         Tab(6).Control(2)=   "OptOrdem(0)"
         Tab(6).Control(3)=   "ListaFornPro"
         Tab(6).Control(4)=   "CmdVerTab_6"
         Tab(6).Control(5)=   "LblHead(6)"
         Tab(6).ControlCount=   6
         Begin Threed.SSCommand CmdVerTab_4 
            Height          =   420
            Left            =   -64600
            TabIndex        =   127
            ToolTipText     =   "Atualizar Dados e Verificar a Lista"
            Top             =   3130
            Width           =   480
            _Version        =   65536
            _ExtentX        =   847
            _ExtentY        =   741
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   19.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmSicSocRes.frx":187C
         End
         Begin VB.OptionButton OptOrdem 
            Caption         =   "Com Pedido"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   2
            Left            =   -69390
            TabIndex        =   120
            Top             =   3195
            Width           =   2145
         End
         Begin VB.OptionButton OptOrdem 
            Caption         =   "Geral"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   1
            Left            =   -71610
            TabIndex        =   119
            Top             =   3195
            Value           =   -1  'True
            Width           =   915
         End
         Begin VB.OptionButton OptOrdem 
            Caption         =   "Ganhadores"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   0
            Left            =   -74250
            TabIndex        =   118
            Top             =   3195
            Width           =   1395
         End
         Begin VB.ListBox ListaFornPro 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2490
            Left            =   -74850
            TabIndex        =   117
            ToolTipText     =   "Click para Verificar o Vencedor do Produto"
            Top             =   600
            Width           =   10600
         End
         Begin VB.ListBox ListaNaoCotado 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2700
            Left            =   -74850
            Sorted          =   -1  'True
            TabIndex        =   98
            ToolTipText     =   "Click para Verificar o Vencedor do Produto"
            Top             =   650
            Width           =   10600
         End
         Begin VB.ListBox ListaPrePedido 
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
            Left            =   -74850
            Sorted          =   -1  'True
            TabIndex        =   94
            ToolTipText     =   "Duplo Click para Verificar o Pré Pedido"
            Top             =   600
            Width           =   10600
         End
         Begin VB.ListBox ListaSocResDemoPre 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   -74900
            TabIndex        =   92
            ToolTipText     =   "Duplo Click para Jogar para Pré Pedido"
            Top             =   2400
            Width           =   10000
         End
         Begin VB.Frame FraCotacaoPrincipal 
            Caption         =   "FraCotacaoPrincipal"
            Height          =   3105
            Left            =   -74800
            TabIndex        =   58
            Top             =   400
            Width           =   10500
            Begin VB.Frame FraCotacao 
               Caption         =   "FraCotacao"
               Height          =   2800
               Left            =   100
               TabIndex        =   59
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollCotacao 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   103
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraCotacaoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   60
                  Top             =   2300
                  Width           =   1600
                  Begin Threed.SSCommand CmdCotacao 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   61
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":1E9E
                  End
                  Begin Threed.SSCommand CmdCotacao 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   99
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":21B8
                  End
                  Begin Threed.SSCommand CmdCotacao 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   100
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":2312
                  End
                  Begin Threed.SSCommand CmdCotacao 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   101
                     ToolTipText     =   "Importar Cotações Base Tomada de Preços"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":28AC
                  End
                  Begin Threed.SSCommand CmdCotacao 
                     Height          =   300
                     Index           =   4
                     Left            =   1200
                     TabIndex        =   102
                     ToolTipText     =   "Ordernar Vencedores"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":2A06
                  End
               End
               Begin VB.Frame FraCotacaoBase 
                  Caption         =   "FraCotacaoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   62
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraCotacaoNavega 
                     Caption         =   "FraCotacaoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   63
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridCotacao 
                        Bindings        =   "FrmSicSocRes.frx":2FA0
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   64
                        Top             =   250
                        Width           =   25000
                        _ExtentX        =   44106
                        _ExtentY        =   2514
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
                        BorderStyle     =   0
                        HeadLines       =   1
                        RowHeight       =   15
                        FormatLocked    =   -1  'True
                        BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        ColumnCount     =   12
                        BeginProperty Column00 
                           DataField       =   "Fornecedor"
                           Caption         =   "Fornecedor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column01 
                           DataField       =   "FornecedorNome"
                           Caption         =   "Nome"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
                           DataField       =   "Produto"
                           Caption         =   "Produto"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column03 
                           DataField       =   "ProdutoNome"
                           Caption         =   "Descrição"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "ConversorUnidade"
                           Caption         =   "Un"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "Qtdmin"
                           Caption         =   "Qtd.Min."
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "Unitario"
                           Caption         =   "Unitario"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "Frete"
                           Caption         =   "Frete"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column08 
                           DataField       =   "Encargos"
                           Caption         =   "Encargos"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column09 
                           DataField       =   "Total"
                           Caption         =   "Total"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "DifIcms"
                           Caption         =   "Dif.Icms"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column11 
                           DataField       =   "Ordem"
                           Caption         =   "Ordem"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   3000,189
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   705,26
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   555,024
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraCotacaoDados 
                     Caption         =   "                                                                                           FraCotacaoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   65
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   3510
                        Locked          =   -1  'True
                        TabIndex        =   77
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.ComboBox TxtGridCotacaoCmb 
                        Height          =   330
                        Index           =   2
                        Left            =   930
                        Sorted          =   -1  'True
                        TabIndex        =   68
                        Top             =   0
                        Width           =   390
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   10
                        Left            =   3210
                        TabIndex        =   76
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   9
                        Left            =   2925
                        TabIndex        =   75
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   8
                        Left            =   2640
                        TabIndex        =   74
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   7
                        Left            =   2355
                        TabIndex        =   73
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   72
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   71
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   4
                        Left            =   1500
                        Locked          =   -1  'True
                        TabIndex        =   70
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   69
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   1
                        Left            =   645
                        TabIndex        =   67
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridCotacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   0
                        Left            =   360
                        TabIndex        =   66
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdCotacaoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":2FB8
                  Style           =   1  'Graphical
                  TabIndex        =   78
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCotacaoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":3882
                  Style           =   1  'Graphical
                  TabIndex        =   79
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCotacaoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":414C
                  Style           =   1  'Graphical
                  TabIndex        =   80
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdCotacaoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":4A16
                  Style           =   1  'Graphical
                  TabIndex        =   81
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdCotacaoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   82
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
               Begin Threed.SSCommand CmdTomadaPadrao 
                  Height          =   540
                  Left            =   60
                  TabIndex        =   83
                  ToolTipText     =   "Gerar Automaticamente as Tomadas de Preços Baseado no Padrão"
                  Top             =   2160
                  Width           =   540
                  _Version        =   65536
                  _ExtentX        =   953
                  _ExtentY        =   953
                  _StockProps     =   78
                  AutoSize        =   1
                  Picture         =   "FrmSicSocRes.frx":52E0
               End
            End
         End
         Begin VB.ListBox ListaSocResDemo 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1500
            Left            =   -74900
            Sorted          =   -1  'True
            TabIndex        =   90
            ToolTipText     =   "Click para Verificar o Vencedor do Produto"
            Top             =   600
            Width           =   10800
         End
         Begin VB.ListBox ListaPrePedidoItem 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1545
            Left            =   -74850
            Sorted          =   -1  'True
            TabIndex        =   96
            Top             =   1550
            Width           =   10600
         End
         Begin VB.ListBox ListaSocRes 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2400
            Left            =   -74850
            Sorted          =   -1  'True
            TabIndex        =   57
            Top             =   600
            Width           =   10500
         End
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   200
            TabIndex        =   10
            Top             =   400
            Width           =   10500
            Begin VB.Frame FraSoc 
               Height          =   2955
               Left            =   10170
               TabIndex        =   53
               Top             =   630
               Width           =   10455
               Begin VB.CommandButton CmdVerSocOk 
                  Caption         =   "&Ok"
                  Height          =   500
                  Left            =   70
                  TabIndex        =   55
                  Top             =   2400
                  Width           =   10300
               End
               Begin VB.ListBox ListaSoc 
                  BackColor       =   &H80000018&
                  BeginProperty Font 
                     Name            =   "Lucida Console"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   2205
                  Left            =   70
                  TabIndex        =   54
                  ToolTipText     =   "Click para Observações"
                  Top             =   180
                  Width           =   10300
               End
            End
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   100
               TabIndex        =   11
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   18
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   12
                  Top             =   2300
                  Width           =   1600
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   13
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":5BBA
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   14
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":5ED4
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   15
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":602E
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   3
                     Left            =   900
                     TabIndex        =   16
                     ToolTipText     =   "Importar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":65C8
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   4
                     Left            =   1200
                     TabIndex        =   17
                     ToolTipText     =   "Verificar Existência de Solicitações não Finalizadas"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmSicSocRes.frx":6722
                  End
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   19
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   20
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmSicSocRes.frx":687C
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   21
                        Top             =   250
                        Width           =   26000
                        _ExtentX        =   45852
                        _ExtentY        =   2514
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
                        BorderStyle     =   0
                        HeadLines       =   1
                        RowHeight       =   15
                        FormatLocked    =   -1  'True
                        BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        ColumnCount     =   25
                        BeginProperty Column00 
                           DataField       =   "Produto"
                           Caption         =   "Produto"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column01 
                           DataField       =   "NomeComplementar"
                           Caption         =   "Descrição"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
                           DataField       =   "ConversorUnidade"
                           Caption         =   "Un"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column03 
                           DataField       =   "Pedido"
                           Caption         =   "Pedido"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "QtdTT"
                           Caption         =   "Qtd.Total"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "Qtd01"
                           Caption         =   "Qtd.LJ 01"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "Qtd02"
                           Caption         =   "Qtd.LJ 02"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "Qtd03"
                           Caption         =   "Qtd.LJ 03"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column08 
                           DataField       =   "Qtd04"
                           Caption         =   "Qtd.LJ 04"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column09 
                           DataField       =   "Qtd05"
                           Caption         =   "Qtd.LJ 05"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "Qtd06"
                           Caption         =   "Qtd.LJ 06"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column11 
                           DataField       =   "Qtd07"
                           Caption         =   "Qtd.LJ 07"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column12 
                           DataField       =   "Qtd08"
                           Caption         =   "Qtd.LJ 08"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column13 
                           DataField       =   "Qtd09"
                           Caption         =   "Qtd.LJ 09"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column14 
                           DataField       =   "Qtd10"
                           Caption         =   "Qtd.LJ 10"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column15 
                           DataField       =   "Qtd11"
                           Caption         =   "Qtd.LJ 11"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column16 
                           DataField       =   "Qtd12"
                           Caption         =   "Qtd.LJ 12"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column17 
                           DataField       =   "Qtd13"
                           Caption         =   "Qtd.LJ 13"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column18 
                           DataField       =   "Qtd14"
                           Caption         =   "Qtd.LJ 14"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column19 
                           DataField       =   "Qtd15"
                           Caption         =   "Qtd.LJ 15"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column20 
                           DataField       =   "Qtd16"
                           Caption         =   "Qtd.LJ 16"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column21 
                           DataField       =   "Qtd17"
                           Caption         =   "Qtd.LJ 17"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column22 
                           DataField       =   "Qtd18"
                           Caption         =   "Qtd.LJ 18"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column23 
                           DataField       =   "Qtd19"
                           Caption         =   "Qtd.LJ 19"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column24 
                           DataField       =   "Qtd20"
                           Caption         =   "Qtd.LJ 20"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   705,26
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   5999,812
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   450,142
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1049,953
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column13 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column15 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column16 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column17 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column18 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column19 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column20 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column21 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column22 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column23 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column24 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   178
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   500
                     Left            =   200
                     TabIndex        =   22
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   24
                        Left            =   7200
                        TabIndex        =   47
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   23
                        Left            =   6915
                        TabIndex        =   46
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   22
                        Left            =   6630
                        TabIndex        =   45
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   21
                        Left            =   6345
                        TabIndex        =   44
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   20
                        Left            =   6060
                        TabIndex        =   43
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   19
                        Left            =   5775
                        TabIndex        =   42
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   18
                        Left            =   5490
                        TabIndex        =   41
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   17
                        Left            =   5205
                        TabIndex        =   40
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   16
                        Left            =   4920
                        TabIndex        =   39
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   15
                        Left            =   4635
                        TabIndex        =   38
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   14
                        Left            =   4350
                        TabIndex        =   37
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   13
                        Left            =   4065
                        TabIndex        =   36
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   12
                        Left            =   3780
                        TabIndex        =   35
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   11
                        Left            =   3495
                        TabIndex        =   34
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3210
                        TabIndex        =   33
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2925
                        TabIndex        =   32
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2640
                        TabIndex        =   31
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2355
                        TabIndex        =   30
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   29
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   28
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   27
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        Locked          =   -1  'True
                        TabIndex        =   26
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   25
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   24
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   23
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":6894
                  Style           =   1  'Graphical
                  TabIndex        =   48
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":715E
                  Style           =   1  'Graphical
                  TabIndex        =   49
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":7A28
                  Style           =   1  'Graphical
                  TabIndex        =   50
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmSicSocRes.frx":82F2
                  Style           =   1  'Graphical
                  TabIndex        =   51
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   52
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
            End
         End
         Begin Threed.SSCommand CmdVerTab_1 
            Height          =   420
            Left            =   -64620
            TabIndex        =   125
            ToolTipText     =   "Atualizar Dados e Verificar a Lista"
            Top             =   3060
            Width           =   480
            _Version        =   65536
            _ExtentX        =   847
            _ExtentY        =   741
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   19.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmSicSocRes.frx":8BBC
         End
         Begin Threed.SSCommand CmdVerTab_6 
            Height          =   420
            Left            =   -64600
            TabIndex        =   128
            ToolTipText     =   "Atualizar Dados e Verificar a Lista"
            Top             =   3130
            Width           =   480
            _Version        =   65536
            _ExtentX        =   847
            _ExtentY        =   741
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   19.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmSicSocRes.frx":91DE
         End
         Begin Threed.SSCommand CmdVerTab_3 
            Height          =   420
            Left            =   -64600
            TabIndex        =   126
            ToolTipText     =   "Atualizar Dados e Verificar a Lista"
            Top             =   3130
            Width           =   480
            _Version        =   65536
            _ExtentX        =   847
            _ExtentY        =   741
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   19.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmSicSocRes.frx":9800
         End
         Begin VB.Label LblHead 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            Caption         =   "Vencedores"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   180
            Index           =   8
            Left            =   -64840
            TabIndex        =   124
            Top             =   2910
            Width           =   750
         End
         Begin VB.Image CmdVencedores 
            Height          =   920
            Left            =   -64860
            Picture         =   "FrmSicSocRes.frx":9E22
            Stretch         =   -1  'True
            ToolTipText     =   "Gerar Pedidos Automáticamente de todos os Ganhadores"
            Top             =   2200
            Width           =   850
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   "OR FORNECEDOR                  QTD PRODUTO                             UNITARIO  DATA"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   6
            Left            =   -74850
            TabIndex        =   121
            Top             =   400
            Width           =   10605
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " DESCRIÇÃO                                   CÓDIGO REFERENCIA QTD UN CONVERS  QTD UN"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   5
            Left            =   -74850
            TabIndex        =   97
            Top             =   450
            Width           =   10605
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " DESCRIÇÃO                     REFER. CÓDIGO  QTD UN  UNIT. FRETE  ENCAR   TOTAL ICMS"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   4
            Left            =   -74850
            TabIndex        =   95
            Top             =   1350
            Width           =   10600
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " FORNECEDOR                                           CÓDIGO           TOTAL GERAL"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   3
            Left            =   -74850
            TabIndex        =   93
            Top             =   400
            Width           =   10600
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " FORNECEDOR                              ORDEM QUANT  UNITÁRIO     TOTAL  PRÉ TOTAL"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   2
            Left            =   -74900
            TabIndex        =   91
            Top             =   2220
            Width           =   10000
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " DESCRIÇÃO                                   CÓDIGO REFERENCIA QUANTIDADE"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   1
            Left            =   -74900
            TabIndex        =   89
            Top             =   400
            Width           =   10800
         End
         Begin VB.Label LblHead 
            BackColor       =   &H8000000D&
            Caption         =   " DESCRIÇÃO                                   CÓDIGO REFEREN    QUANTIDADE"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   0
            Left            =   -74850
            TabIndex        =   56
            Top             =   400
            Width           =   10545
         End
      End
      Begin VB.TextBox TxtUsuario 
         Height          =   315
         Left            =   6990
         MaxLength       =   30
         TabIndex        =   9
         Top             =   470
         Width           =   4050
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6990
         MaxLength       =   10
         TabIndex        =   4
         Top             =   150
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   990
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   6
         Top             =   470
         Width           =   420
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   990
         MaxLength       =   10
         TabIndex        =   2
         Top             =   150
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   104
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
         TabIndex        =   105
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSocRes.frx":BA02
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   106
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSocRes.frx":C154
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   107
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
         TabIndex        =   108
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSocRes.frx":C8A6
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   109
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSocRes.frx":CFF8
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   110
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmSicSocRes.frx":D74A
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   111
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   112
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
         Top             =   5430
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
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   30
         Top             =   5340
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   13
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":DCE4
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":E000
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":E31C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":E638
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":EF14
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":F230
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":F684
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":FAD8
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":FDF4
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":1010E
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":109E8
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":112C2
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSocRes.frx":1185C
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdImprimir 
         Height          =   540
         Left            =   10140
         TabIndex        =   122
         ToolTipText     =   "Imprimir o Registro em Destaque"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmSicSocRes.frx":11DF6
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "TODOS OS DADOS DEVERÃO SER INFORMADOS EM UNIDADE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   1400
         TabIndex        =   129
         Top             =   5630
         Width           =   8700
      End
      Begin VB.Label LblSol 
         BackColor       =   &H0000FFFF&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   350
         Left            =   150
         TabIndex        =   116
         Top             =   4420
         Width           =   10000
      End
      Begin VB.Label LblUsuário 
         AutoSize        =   -1  'True
         Caption         =   "&Usuário :"
         Height          =   210
         Left            =   6285
         TabIndex        =   8
         Top             =   470
         Width           =   645
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   6285
         TabIndex        =   3
         Top             =   150
         Width           =   420
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1440
         TabIndex        =   7
         Top             =   470
         Width           =   4065
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   240
         TabIndex        =   5
         Top             =   470
         Width           =   720
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   240
         TabIndex        =   1
         Top             =   150
         Width           =   690
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   150
         TabIndex        =   114
         Top             =   4770
         Width           =   10000
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   113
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
         NumButtons      =   14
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
            Key             =   "CmdWebTx"
            Object.ToolTipText     =   "Exportar para WEB "
            ImageIndex      =   12
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdWebRx"
            Object.ToolTipText     =   "Importar da WEB"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmSicSocRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblSicSocRes As Recordset
Dim TblSicSocResAux As Recordset
Dim Registro As String
Dim TabelaCriada As String
Dim MaxEmpr As String
'******************* Item **********************************
Dim WithEvents TblGridSicSocResItem As Recordset
Attribute TblGridSicSocResItem.VB_VarHelpID = -1
Dim ColunaItemSel As String
'******************* Cotacao *******************************
Dim WithEvents TblGridSicSocResCot As Recordset
Attribute TblGridSicSocResCot.VB_VarHelpID = -1
Dim ColunaCotacaoSel As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '-------------------------------------------------------------------------------
    SQL = "SELECT MAX(Codigo) AS Empresa FROM CadEmpresa WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MaxEmpr = MNull(TblCons("Empresa"))
    Set TblCons = Nothing
    If MaxEmpr = "" Then
       MaxEmpr = "01"
    End If
    '-------------------------------------------------------------------------------

    '******************* Item **********************************
    TabelaTmp = "SicSocResItemTmp"
    IndiceTmp = "Registro,Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'-------------------------------------------------------------------------------
    Set TblGridSicSocResItem = New Recordset
'-------------------------------------------------------------------------------
'******************* Cotacao *******************************
    TabelaTmp = "SicSocResCotTmp"
    IndiceTmp = "Registro,Fornecedor,Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'-------------------------------------------------------------------------------
    Set TblGridSicSocResCot = New Recordset
'******************* PrePedido******************************
    TabelaTmp = "SicSocResPedTmp"
    IndiceTmp = "Registro,Fornecedor,Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'-------------------------------------------------------------------------------
    Set TblGridSicSocResPed = New Recordset
'-------------------------------------------------------------------------------
    TabNavegacao.Tab = 0
'-------------------------------------------------------------------------------
    PosicionarGrid
    Me.Show
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '-------------------------------------------------------------------------------*****************************************************************
    'HELP
    '-------------------------------------------------------------------------------*****************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
    If Not (ArquivExiste(Arq)) Then
        On Error GoTo ExitBoton
        For A = 1 To 30
            Txt = TlbOpcoes.Buttons(A).Caption
        Next A
ExitBoton:
        On Error GoTo 0
        TlbOpcoes.Buttons(A - 2).Visible = False
        TlbOpcoes.Buttons(A - 1).Visible = False
    End If
    '-------------------------------------------------------------------------------*****************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    For A = 1 To 13
        TlbOpcoes.Buttons(A).Enabled = True
    Next A
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptRegistro.Visible = False
    OptEmpresa.Visible = False
    OptRegistro.Value = False
    OptEmpresa.Value = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    For A = 1 To 13
        TlbOpcoes.Buttons(A).Enabled = False
    Next A
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtUsuario.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtUsuario.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If Opcao <> "C" And TxtRegistro = "" Then Exit Sub
    If TblSicSocRes.EOF Or TblSicSocRes.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM SicSocRes WHERE Registro = " + AspTip + TblSicSocRes("Registro") + AspTip
    Set TblSicSocResAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblSicSocResAux("Registro"))) Then TxtRegistro = Trim(TblSicSocResAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblSicSocResAux("Empresa"))) Then TxtEmpresa = Trim(TblSicSocResAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblSicSocResAux("Data"))) Then TxtData = Trim(TblSicSocResAux("Data")) Else TxtData = ""
    If Not (IsNull(TblSicSocResAux("Usuario"))) Then TxtUsuario = Trim(TblSicSocResAux("Usuario")) Else TxtUsuario = ""
    If Not (IsNull(TblSicSocResAux("WebTx"))) Then ChkWebTx.Value = 1 Else ChkWebTx.Value = 0
    If Not (IsNull(TblSicSocResAux("WebRx"))) Then ChkWebRx.Value = 1 Else ChkWebRx.Value = 0
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
'-------------------------------------------------------------------------------
'-------------------------------------------------------------------------------
'-------------------------------------------------------------------------------
    On Error GoTo 0
'-------------------------------------------------------------------------------
    TabelaCriada = ""
    CriarTabelaTmp
'-------------------------------------------------------------------------------
    DisplayItem
    DisplayCotacao
'-------------------------------------------------------------------------------
    TabNavegacao.Enabled = True
'-------------------------------------------------------------------------------
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
'******************* Item **********************************
    SQL = "DELETE SicSocResItemTmp"
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
    SQL = "INSERT INTO SicSocResItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocResItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
'******************* Cotacao *******************************
    SQL = "DELETE SicSocResCotTmp"
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
    SQL = "INSERT INTO SicSocResCotTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocResCot " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
'******************* PrePedido******************************
    SQL = "DELETE SicSocResPedTmp"
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
    SQL = "INSERT INTO SicSocResPedTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocResPed " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
        CmdOkEfetivar.Visible = True
        CmdImprimir.Visible = True
    End If
End Sub
Private Sub CmdImprimir_Click()
    Screen.MousePointer = vbHourglass
    SQL = "DROP TABLE " + UsuarioOracle + ".SicSocResRel" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------*****************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".SicSocResRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM SicSocRes WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------*****************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "SicSocRes.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório do Resumo de Solicitações , Cotações e Gerador de Pedidos"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    '-------------------------------------------------------------------------------*****************************************************************
    Arquivo.BeginTrans
    '-------------------------------------------------------------------------------*****************************************************************
    SQL = "DELETE SicSocResPedTmp WHERE Registro=" + MSqlStr(TxtRegistro) + " AND  Total = 0 "
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------*****************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = TxtUsuario: CpoMas(NCpo) = "A30"
'******************* Item **********************************
    SQL = "DELETE FROM SicSocResItem WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* Cotacao *******************************
    SQL = "DELETE FROM SicSocResCot WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* PrePedido******************************
    SQL = "DELETE FROM SicSocResPed WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM SicSocRes WHERE Registro=" + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
         '-------------------------------------------------------------------------------
        SQL = "UPDATE SicSoc SET " + Chr(13)
        SQL = SQL + " Cotacao = NULL" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Cotacao = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '-------------------------------------------------------------------------------*************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '-------------------------------------------------------------------------------*************************************************************
        SQL = "SELECT Max(Registro) FROM SicSocRes"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
        '-------------------------------------------------------------------------------*************************************************************
        Mult = False
10
        SQL = "SELECT * FROM SicSocRes WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtRegistro) < Val(MaxRegistro) Then TxtRegistro = MaxRegistro
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            CpoTxt(1) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO SicSocRes(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES (" + Chr(13)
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
If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
If Mult = True Then
'******************* Item **********************************
    SQL = "UPDATE SicSocResItemTmp SET Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* Cotacao *******************************
    SQL = "UPDATE SicSocResCotTmp SET Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* PrePedido******************************
    SQL = "UPDATE SicSocResPedTmp SET Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
End If
'******************* Item **********************************
    SQL = "INSERT INTO SicSocResItem "
    SQL = SQL + " SELECT * FROM SicSocResItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* Cotacao *******************************
    SQL = "INSERT INTO SicSocResCot "
    SQL = SQL + " SELECT * FROM SicSocResCotTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* PrePedido******************************
    SQL = "INSERT INTO SicSocResPed "
    SQL = SQL + " SELECT * FROM SicSocResPedTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE SicSocRes SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + MascRet + AspTip
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + AspTip + Registro + AspTip
        AbreTabela.SqlSELECT (SQL)
'******************* Item **********************************
    SQL = "INSERT INTO SicSocResItem "
    SQL = SQL + " SELECT * FROM SicSocResItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* Cotacao *******************************
    SQL = "INSERT INTO SicSocResCot "
    SQL = SQL + " SELECT * FROM SicSocResCotTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'******************* PrePedido******************************
    SQL = "INSERT INTO SicSocResPed "
    SQL = SQL + " SELECT * FROM SicSocResPedTmp WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
'-------------------------------------------------------------------------------
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
ExitSub:
    '-------------------------------------------------------------------------------*****************************************************************
    Arquivo.CommitTrans
    '-------------------------------------------------------------------------------*****************************************************************
End Sub
Private Sub Limpa_Campos()
    FraSoc.Visible = False
    FraTomadaPadrao.Visible = False
    LblSol.Visible = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtUsuario = ""
    LblEmpresaDescricao.Caption = ""
    CmdOkEfetivar.Visible = False
    CmdImprimir.Visible = False
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
'-------------------------------------------------------------------------------
    If Opcao <> "C" Then TabNavegacao.Tab = 0
'-------------------------------------------------------------------------------
'******************* Item **********************************
    ScrollItem = 0
    For A = 0 To 24
        TxtGridItem(A) = ""
    Next A
'-------------------------------------------------------------------------------
    On Error Resume Next
    SQL = "DELETE SicSocResItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'-------------------------------------------------------------------------------
    On Error Resume Next
    TblGridSicSocResItem.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridSicSocResItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridSicSocResItem
'-------------------------------------------------------------------------------
TabNavegacao.Enabled = False
'******************* Cotacao *******************************
    ScrollCotacao = 0
    For A = 0 To 11
        If A = 2 Then TxtGridCotacaoCmb(A) = ""
        If A <> 2 Then TxtGridCotacao(A) = ""
    Next A
'-------------------------------------------------------------------------------
    On Error Resume Next
    SQL = "DELETE SicSocResCotTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'-------------------------------------------------------------------------------
    On Error Resume Next
    TblGridSicSocResCot.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridSicSocResCot.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCotacao.DataSource = TblGridSicSocResCot
'******************* Listas  *******************************
ListaSocRes.Clear
ListaSocResDemo.Clear
ListaSocResDemoPre.Clear
ListaPrePedido.Clear
ListaPrePedidoItem.Clear
ListaNaoCotado.Clear
ListaFornPro.Clear
OptOrdem(1).Value = True
End Sub
Private Sub Botao_Gravar()
'-------------------------------------------------------------------------------
    TabNavegacao.Tab = 0
'-------------------------------------------------------------------------------
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("SicSocRes") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + AspTip + UCase(CaminhoOracle) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + AspTip + "N" + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then TabNavegacao.Tab = Controle.Tag: Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------*****************************************************************
    'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
    'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
    'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
    'If TxtUsuario  = "" Then TxtUsuario.SetFocus : Exit Sub
    '-------------------------------------------------------------------------------*****************************************************************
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
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptRegistro.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdWebTx" Then
        FrmSicSocWebTx.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdWebRx" Then
        FrmSicSocWebRx.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        FrmRelSicSocRes.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridSicSocRes.Show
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
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    DoEvents
    If TabNavegacao.Tab <> 0 Then
        LblSol.Visible = False
    End If
    If TabNavegacao.Tab = 2 Then
        If CaminhoCliente = "SAVEG" Then
           CmdCotacao(3).Visible = False
           CmdCotacao(4).Visible = False
        End If
        CmdCotacao_Click (0)
        DoEvents
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadSicSocRes WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
            If Not (TblSicSocRes.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptRegistro_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '-------------------------------------------------------------------------------*****************************************************************
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '-------------------------------------------------------------------------------*****************************************************************
10
    Gravar.Enabled = False
    TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        If Opcao <> "I" Then
            Limpa_Campos
        End If
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblSicSocRes.MoveFirst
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
    If TblSicSocRes.BOF Then Exit Sub
    TblSicSocRes.MovePrevious
    If TblSicSocRes.BOF Then Exit Sub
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
    If TblSicSocRes.EOF Then Exit Sub
    TblSicSocRes.MoveNext
    If TblSicSocRes.EOF Then Exit Sub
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
    TblSicSocRes.MoveLast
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
    On Error Resume Next
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
    On Error Resume Next
    Navega.SelStart = TblSicSocRes.AbsolutePosition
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
    TblSicSocRes.MoveFirst
    TblSicSocRes.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM SicSocRes"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------*****************************************************************
    SQL = "SELECT Registro FROM SicSocRes ORDER BY Registro"
    Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
    TblSicSocRes.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM SicSocRes"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------*****************************************************************
    SQL = "SELECT Registro FROM SicSocRes ORDER BY Empresa"
    Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
    TblSicSocRes.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        SQL = "SELECT Max(SicSocRes.Registro) AS Registro FROM SicSocRes"
        Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblSicSocRes("Registro")) Then
            TxtRegistro = "1"
        Else
            TxtRegistro = CStr(Val(TblSicSocRes("Registro")) + 1)
        End If
        MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    Else
        SQL = "SELECT Max(SicSocRes.Registro) AS Registro FROM SicSocRes"
        Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MNull(TblSicSocRes("Registro"))
    End If
    Set TblSicSocRes = Nothing
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridSicSocRes.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    '-------------------------------------------------------------------------------
    TabNavegacao.Enabled = True
    '-------------------------------------------------------------------------------
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    'If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtEmpresa = "" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    CmdOkEfetivar.Visible = True
    CmdImprimir.Visible = True
    DispLblNavegacao
    SQL = "SELECT Registro FROM SicSocRes WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblSicSocRes = AbreTabela.SqlSELECT(SQL)
    If Not (TblSicSocRes.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: CmdOkEfetivar.Visible = True: CmdImprimir.Visible = True: TabNavegacao.Tab = 0: CmdItem(0).SetFocus: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa = "01"
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And (TxtData = "" Or MVal(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtUsuario_GotFocus()
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario)
    TxtUsuario.BackColor = &H80000016
End Sub
Private Sub TxtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUsuario_LostFocus()
    TxtUsuario.BackColor = &H80000005
End Sub
Private Sub PosicionarGrid()
FraTomadaPadrao.Left = 90
FraTomadaPadrao.Top = 780
'******************* Item **********************************
    FraSoc.Top = 100
    FraSoc.Left = 20
    FraSoc.Visible = False
'-------------------------------------------------------------------------------
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 24
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        If A <= MaxEmpr + 5 Then PosL = PosL + DBGridItem.Columns(A).Width
    Next A
'-------------------------------------------------------------------------------
For A = MaxEmpr + 5 To 24
    TxtGridItem(A).Visible = False
    DBGridItem.Columns(A).Visible = False
Next A
'-------------------------------------------------------------------------------
    FraItemPrincipal.Caption = ""
    FraItem.Caption = ""
    FraItemBase.Caption = ""
    FraItemNavega.Caption = ""
    FraItemDados.Caption = ""
    FraItemBase.BorderStyle = 0
    FraItemNavega.BorderStyle = 0
    FraItemDados.BorderStyle = 0
    FraItemBotao.BorderStyle = 0
'-------------------------------------------------------------------------------
    DBGridItem.Left = 100
    DBGridItem.Top = 50
    DBGridItem.Height = 1420
    DBGridItem.Width = PosL
'-------------------------------------------------------------------------------
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
'-------------------------------------------------------------------------------
    FraItemBase.Left = 700
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
'-------------------------------------------------------------------------------
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1500
    FraItemNavega.Width = PosL + 200
'-------------------------------------------------------------------------------
    FraItemDados.Left = 0
    FraItemDados.Top = 1500
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
'-------------------------------------------------------------------------------
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 1600
'-------------------------------------------------------------------------------
    CmdItemFirst.Left = 100
    CmdItemFirst.Top = 500
    CmdItemFirst.Height = 300
    CmdItemFirst.Width = 300
'-------------------------------------------------------------------------------
    CmdItemPrevious.Left = 100
    CmdItemPrevious.Top = 800
    CmdItemPrevious.Height = 300
    CmdItemPrevious.Width = 300
'-------------------------------------------------------------------------------
    CmdItemNext.Left = 100
    CmdItemNext.Top = 1100
    CmdItemNext.Height = 300
    CmdItemNext.Width = 300
'-------------------------------------------------------------------------------
    CmdItemLast.Left = 100
    CmdItemLast.Top = 1400
    CmdItemLast.Height = 300
    CmdItemLast.Width = 300
'-------------------------------------------------------------------------------
    CmdItemScroll.Left = 500
'-------------------------------------------------------------------------------

'******************* Cotacao *******************************
    PosL = 400
    ScrollCotacao.Min = 0
    ScrollCotacao.Value = 0
    ScrollCotacao.Max = 0
    For A = 0 To 11
        If A = 2 Then
            TxtGridCotacaoCmb(A).Top = 0
            TxtGridCotacaoCmb(A).Left = PosL
            TxtGridCotacaoCmb(A).Width = DBGridCotacao.Columns(A).Width
        Else
            TxtGridCotacao(A).Alignment = DBGridCotacao.Columns(A).Alignment
            TxtGridCotacao(A).Top = 0
            TxtGridCotacao(A).Left = PosL
            TxtGridCotacao(A).Width = DBGridCotacao.Columns(A).Width
        End If
        ScrollCotacao.Max = ScrollCotacao.Max + DBGridCotacao.Columns(A).Width
        PosL = PosL + DBGridCotacao.Columns(A).Width
    Next A
'-------------------------------------------------------------------------------
    FraCotacaoPrincipal.Caption = ""
    FraCotacao.Caption = ""
    FraCotacaoBase.Caption = ""
    FraCotacaoNavega.Caption = ""
    FraCotacaoDados.Caption = ""
    FraCotacaoBase.BorderStyle = 0
    FraCotacaoNavega.BorderStyle = 0
    FraCotacaoDados.BorderStyle = 0
    FraCotacaoBotao.BorderStyle = 0
'-------------------------------------------------------------------------------
    DBGridCotacao.Left = 100
    DBGridCotacao.Top = 50
    DBGridCotacao.Height = 1420
    DBGridCotacao.Width = PosL
'-------------------------------------------------------------------------------
    FraCotacao.Left = 100
    FraCotacao.Top = 150
    FraCotacao.Height = 2800
    FraCotacao.Width = 10300
'-------------------------------------------------------------------------------
    FraCotacaoBase.Left = 700
    FraCotacaoBase.Top = 120
    FraCotacaoBase.Height = 2100
    FraCotacaoBase.Width = PosL + 100
'-------------------------------------------------------------------------------
    FraCotacaoNavega.Left = 0
    FraCotacaoNavega.Top = 0
    FraCotacaoNavega.Height = 1500
    FraCotacaoNavega.Width = PosL + 200
'-------------------------------------------------------------------------------
    FraCotacaoDados.Left = 0
    FraCotacaoDados.Top = 1500
    FraCotacaoDados.Height = 500
    FraCotacaoDados.Width = PosL + 200
'-------------------------------------------------------------------------------
    FraCotacaoBotao.Left = 1000
    FraCotacaoBotao.Top = 2300
    FraCotacaoBotao.Height = 400
    FraCotacaoBotao.Width = 1600
'-------------------------------------------------------------------------------
    CmdCotacaoFirst.Left = 100
    CmdCotacaoFirst.Top = 500
    CmdCotacaoFirst.Height = 300
    CmdCotacaoFirst.Width = 300
'-------------------------------------------------------------------------------
    CmdCotacaoPrevious.Left = 100
    CmdCotacaoPrevious.Top = 800
    CmdCotacaoPrevious.Height = 300
    CmdCotacaoPrevious.Width = 300
'-------------------------------------------------------------------------------
    CmdCotacaoNext.Left = 100
    CmdCotacaoNext.Top = 1100
    CmdCotacaoNext.Height = 300
    CmdCotacaoNext.Width = 300
'-------------------------------------------------------------------------------
    CmdCotacaoLast.Left = 100
    CmdCotacaoLast.Top = 1400
    CmdCotacaoLast.Height = 300
    CmdCotacaoLast.Width = 300
'-------------------------------------------------------------------------------
    CmdCotacaoScroll.Left = 500
'-------------------------------------------------------------------------------
End Sub
Private Sub ScrollItem_Change()
'******************* Item **********************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub ScrollCotacao_Change()
'******************* Cotacao *******************************
    FraCotacaoNavega.Left = -ScrollCotacao.Value
    FraCotacaoDados.Left = -ScrollCotacao.Value
End Sub
'-------------------------------------------------------------------------------
'******************* Item **********************************
'-------------------------------------------------------------------------------
Private Sub VerificarImportarSoc()
    Msg = MsgBox("Verificar AS Solicitações Finanlizadas ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
    FinalizaOk = False: If Msg = vbYes Then FinalizaOk = True
    Screen.MousePointer = vbHourglass
    SQL = "SELECT  " + Chr(13)
    SQL = SQL + " SicSoc.Registro AS Registro, " + Chr(13)
    SQL = SQL + " SicSoc.Empresa AS Empresa, " + Chr(13)
    SQL = SQL + " SicSoc.Data AS Data, " + Chr(13)
    SQL = SQL + " SicSoc.Usuario AS Usuario, " + Chr(13)
    SQL = SQL + " SicSoc.Tabela AS Tabela, " + Chr(13)
    SQL = SQL + " SicCotVinc.Descricao AS Descricao, " + Chr(13)
    SQL = SQL + " SicCotVinc.Associado AS Associado, " + Chr(13)
    SQL = SQL + " CadAssociado.Nome AS AssociadoNome, " + Chr(13)
    SQL = SQL + " SicSoc.Observacao " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSoc, SicCotVinc, CadAssociado " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSoc.Tabela = SicCotVinc.Registro " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicCotVinc.Associado = CadAssociado.Codigo " + Chr(13)
    If FinalizaOk = False Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.Cotacao IS NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.Pedido IS NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.LiberadoOk IS NULL " + Chr(13)
    End If
    If FinalizaOk = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.Cotacao IS NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.Pedido IS NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSoc.LiberadoOk IS NOT NULL " + Chr(13)
    End If
    SQL = SQL + " ORDER BY SicSoc.Empresa,SicSoc.Data,SicSoc.Tabela,SicSoc.Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    FraSoc.Visible = True
    ListaSoc.Clear
    ListaSoc.AddItem (String(100, "="))
    If Msg = vbNo Then ListaSoc.AddItem (Space(30) + "SOLICITAÇÕES NÃO FINALIZADAS")
    If Msg = vbYes Then ListaSoc.AddItem (Space(30) + "SOLICITAÇÕES FINALIZADAS")
    ListaSoc.AddItem (String(100, "="))
    ListaSoc.AddItem (UCase(" EE Registro    Data    Usuario        Tabela Proprietário    Observação              "))
    ListaSoc.AddItem ("--------------------------------------------------------------------------------------------")
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           Ms = TblCons("Empresa") + " "
           Ms = Ms + TblCons("Registro") + " "
           Ms = Ms + Format(TblCons("Data"), "DD/MM/YY") + " "
           Ms = Ms + " " + Left(TblCons("Usuario") + Space(15), 15) + " "
           Ms = Ms + " " + TblCons("Tabela") + " "
           Ms = Ms + " " + Left(TblCons("AssociadoNome") + Space(15), 15) + " " + MNull(TblCons("Observacao"))
           ListaSoc.AddItem (Ms)
           TblCons.MoveNext
       Wend
    End If
    ListaSoc.AddItem (String(100, "="))
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaSoc_Click()
    Ms = Mid(ListaSoc.List(ListaSoc.ListIndex), 63)
    MsgBox (Ms), vbApplicationModal, "Observações ..."
End Sub
Private Sub CmdVerSocOk_Click()
    FraSoc.Visible = False
    ListaSoc.Clear
    CmdItem(0).SetFocus
End Sub
Private Sub ImportarSoc()
    Dim ImpTabela As Boolean
    Msg = MsgBox("Deseja Importar agora todas AS Solicitações das Lojas ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        ImpTabela = False
        Msg = MsgBox("Deseja Filtrar Tabelas  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If Msg = vbYes Then ImpTabela = True
        '-------------------------------------------------------------------------------
        If ImpTabela = True Then
           '----------------------------------------------------------------------------
           SQL = "SELECT * FROM CadAssociado WHERE Codigo IN (SELECT Associado FROM SicCotVinc GROUP BY Associado)"
           Set TblCons = AbreTabela.SqlSELECT(SQL)
           Check = False: Sort = True
           If Check = False And Sort = False Then LstIdx = 0
           If Check = True And Sort = False Then LstIdx = 1
           If Check = False And Sort = True Then LstIdx = 2
           If Check = True And Sort = True Then LstIdx = 3
           '----------------------------------------------------------------------------
           FrmSelMsgBox.LblSelecao.Caption = "CÓDIGO DO ASSOCIADO"
           FrmSelMsgBox.Lista(LstIdx).Clear
           If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                   FrmSelMsgBox.Lista(LstIdx).AddItem (TblCons("Codigo") + " " + TblCons("Nome"))
                   TblCons.MoveNext
               Wend
           End If
           Set TblCons = Nothing
           FrmSelMsgBox.Show vbModal
           If Transfer = "" Then Exit Sub
           Assoc = MFormat(Transfer, "####")
           '-------------------------------------------------------------------------------
           SQL = "SELECT * FROM SicCotVinc WHERE Associado = " + MSqlStr(Assoc) + "ORDER BY Registro "
           Set TblCons = AbreTabela.SqlSELECT(SQL)
           Check = True: Sort = True
           If Check = False And Sort = False Then LstIdx = 0
           If Check = True And Sort = False Then LstIdx = 1
           If Check = False And Sort = True Then LstIdx = 2
           If Check = True And Sort = True Then LstIdx = 3
           '-------------------------------------------------------------------------------
           FrmSelMsgBox.LblSelecao.Caption = "CÓDIGO DA TABELA"
           FrmSelMsgBox.Lista(LstIdx).Clear
           If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                   FrmSelMsgBox.Lista(LstIdx).AddItem (TblCons("Registro") + " " + MNull(TblCons("Descricao")))
                   TblCons.MoveNext
               Wend
           End If
           Set TblCons = Nothing
           FrmSelMsgBox.Show vbModal
           If Transfer = "" Then Exit Sub
           '-------------------------------------------------------------------------------
            TbsBas = Replace(Transfer, " ", ",")
            '-------------------------------------------------------------------------------
            Tbs = ""
            Tabela = ""
            For A = 1 To Len(TbsBas)
                If Mid(TbsBas, A, 1) = "," Then
                   If Len(Tabela) > 0 Then Tabela = Tabela + ","
                   Tabela = Tabela + MSqlStr(MFormat(Tbs, "###"))
                   Tbs = ""
                Else
                   Tbs = Tbs + Mid(TbsBas, A, 1)
                End If
            Next A
            If Len(Tabela) > 0 Then Tabela = Tabela + ","
            Tabela = Tabela + MSqlStr(MFormat(Tbs, "###"))
            '-------------------------------------------------------------------------------
            If Tabela = "" Then Exit Sub
        End If
        Screen.MousePointer = vbHourglass
        '-------------------------------------------------------------------------------
        Arquivo.BeginTrans
        '-------------------------------------------------------------------------------
        SQL = "DELETE SicSocResItemTmp " + Chr(13)
        SQL = SQL + " WHERE Produto IN ( " + Chr(13)
        SQL = SQL + "             SELECT " + Chr(13)
        SQL = SQL + "             SicSocItem.Produto AS Produto " + Chr(13)
        SQL = SQL + "             FROM  SicSoc,SicSocItem " + Chr(13)
        SQL = SQL + "             WHERE SicSoc.Registro=SicSocItem.Registro " + Chr(13)
        SQL = SQL + "             AND   SicSoc.LiberadoOk IS NOT NULL " + Chr(13)
        SQL = SQL + "             AND   SicSoc.Cotacao IS NULL " + Chr(13)
        SQL = SQL + "             GROUP BY SicSocItem.Produto" + Chr(13)
        SQL = SQL + "             )" + Chr(13)
        If ImpTabela = True Then
            SQL = SQL + " AND   Produto IN (SELECT Produto FROM SicCotVincItem WHERE Registro IN(" + Tabela + "))"
        End If
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSoc.Empresa AS Empresa ," + Chr(13)
        SQL = SQL + " SicSocItem.Produto AS Produto ," + Chr(13)
        SQL = SQL + " SUM(SicSocItem.Quantidade) AS Quantidade " + Chr(13)
        SQL = SQL + " FROM  SicSoc,SicSocItem " + Chr(13)
        SQL = SQL + " WHERE SicSoc.Registro = SicSocItem.Registro " + Chr(13)
        SQL = SQL + " AND   SicSoc.LiberadoOk IS NOT NULL " + Chr(13)
        SQL = SQL + " AND   SicSoc.Cotacao IS NULL " + Chr(13)
        If ImpTabela = True Then
            SQL = SQL + " AND   SicSocItem.Produto IN (SELECT Produto FROM SicCotVincItem WHERE Registro  IN(" + Tabela + "))" + Chr(13)
        End If
        SQL = SQL + " GROUP BY SicSoc.Empresa,SicSocItem.Produto"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Pro = TblCons("Produto")
                Emp = TblCons("Empresa")
                Qtd = TblCons("Quantidade")
                SQL = "SELECT Produto FROM SicSocResItemTmp WHERE Produto = " + AspTip + Pro + AspTip + Chr(13)
                Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                If TblConsOk.EOF Then
                    SQL = "INSERT INTO SicSocResItemTmp (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Produto" + ", " + Chr(13)
                    SQL = SQL + "Pedido" + ", " + Chr(13)
                    SQL = SQL + "QtdTT" + ", " + Chr(13)
                    For A = 1 To 50
                        SQL = SQL + "Qtd" + MFormat(A, "##")
                        If A <> 50 Then
                           SQL = SQL + ", " + Chr(13)
                        Else
                           SQL = SQL + ") " + Chr(13)
                        End If
                    Next A
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                    SQL = SQL + AspTip + Pro + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + "" + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Qtd) + AspTip + ", " + Chr(13)
                    For A = 1 To 50
                        If Emp = A Then
                           SQL = SQL + AspTip + MStr(Qtd) + AspTip
                        Else
                           SQL = SQL + AspTip + MStr(0) + AspTip
                        End If
                        If A <> 50 Then
                            SQL = SQL + "," + Chr(13)
                        Else
                            SQL = SQL + ")" + Chr(13)
                        End If
                    Next A
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = "UPDATE SicSocResItemTmp SET " + Chr(13)
                    SQL = SQL + "QtdTT = QtdTT + " + AspTip + MStr(Qtd) + AspTip + ", " + Chr(13)
                    For A = 1 To 50
                        If Emp = A Then
                           SQL = SQL + " Qtd" + MFormat(A, "##") + " = " + AspTip + MStr(Qtd) + AspTip + Chr(13)
                        End If
                    Next A
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
                    SQL = SQL + " AND   Produto = " + AspTip + Pro + AspTip
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsOk = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
       '-------------------------------------------------------------------------------
        SQL = "UPDATE SicSocResItemTmp SET " + Chr(13)
        SQL = SQL + " QtdTT ="
        For A = 1 To 50
            SQL = SQL + " Qtd" + MFormat(A, "##")
            If A <> 50 Then SQL = SQL + "+"
        Next A
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------
        SQL = "UPDATE SicSoc SET " + Chr(13)
        SQL = SQL + " Cotacao =" + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " WHERE SicSoc.LiberadoOk IS NOT NULL " + Chr(13)
        SQL = SQL + " AND   SicSoc.Cotacao IS NULL "
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------
        Arquivo.CommitTrans
        '-------------------------------------------------------------------------------
        Gravar_Tabela
        Opcao = "A"
        Gravar.Caption = "&Alterar"
        Ler_Tabela
        '-------------------------------------------------------------------------------
        Screen.MousePointer = 0
    End If
    CmdItem(0).SetFocus
End Sub
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdItem(Index).SetFocus
End Sub
Private Sub CmdItem_Click(Index As Integer)
    If ColunaItemSel = "" Then ColunaItemSel = "Produto"
    If Index = 4 Then
       VerificarImportarSoc
       GoTo 1000
    End If
    If Index = 3 Then
       Screen.MousePointer = vbHourglass
       ImportarSoc
       Screen.MousePointer = 0
       GoTo 1000
       Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Produto AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " 'UN' AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Pedido AS " + DBGridItem.Columns(3).DataField + ",  " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.QtdTT AS " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd01 AS " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd02 AS " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd03 AS " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd04 AS " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd05 AS " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd06 AS " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd07 AS " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd08 AS " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd09 AS " + DBGridItem.Columns(13).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd10 AS " + DBGridItem.Columns(14).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd11 AS " + DBGridItem.Columns(15).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd12 AS " + DBGridItem.Columns(16).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd13 AS " + DBGridItem.Columns(17).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd14 AS " + DBGridItem.Columns(18).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd15 AS " + DBGridItem.Columns(19).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd16 AS " + DBGridItem.Columns(20).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd17 AS " + DBGridItem.Columns(21).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd18 AS " + DBGridItem.Columns(22).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd19 AS " + DBGridItem.Columns(23).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Qtd20 AS " + DBGridItem.Columns(24).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResItemTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocResItemTmp.Produto = CadProduto.Codigo " + Chr(13)
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",SicSocResItemTmp.Produto"
        Else
            SQL = SQL + " ORDER BY SicSocResItemTmp.Produto"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridSicSocResItem.Close
        On Error GoTo 0
        TblGridSicSocResItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridSicSocResItem
        If Not (TblGridSicSocResItem.EOF) Then TblGridSicSocResItem.MoveFirst
        '---------------------------------------------------------
        CmdItemDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2).SetFocus: Exit Sub
    For A = 4 To 24
        If MVal(TxtGridItem(4)) = 0 Then TxtGridItem(4) = "0,0"
    Next A
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = "DELETE SicSocResItemTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridItem(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO SicSocResItemTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Pedido" + ", " + Chr(13)
        SQL = SQL + "QtdTT" + ", " + Chr(13)
        SQL = SQL + "Qtd01" + ", " + Chr(13)
        SQL = SQL + "Qtd02" + ", " + Chr(13)
        SQL = SQL + "Qtd03" + ", " + Chr(13)
        SQL = SQL + "Qtd04" + ", " + Chr(13)
        SQL = SQL + "Qtd05" + ", " + Chr(13)
        SQL = SQL + "Qtd06" + ", " + Chr(13)
        SQL = SQL + "Qtd07" + ", " + Chr(13)
        SQL = SQL + "Qtd08" + ", " + Chr(13)
        SQL = SQL + "Qtd09" + ", " + Chr(13)
        SQL = SQL + "Qtd10" + ", " + Chr(13)
        SQL = SQL + "Qtd11" + ", " + Chr(13)
        SQL = SQL + "Qtd12" + ", " + Chr(13)
        SQL = SQL + "Qtd13" + ", " + Chr(13)
        SQL = SQL + "Qtd14" + ", " + Chr(13)
        SQL = SQL + "Qtd15" + ", " + Chr(13)
        SQL = SQL + "Qtd16" + ", " + Chr(13)
        SQL = SQL + "Qtd17" + ", " + Chr(13)
        SQL = SQL + "Qtd18" + ", " + Chr(13)
        SQL = SQL + "Qtd19" + ", " + Chr(13)
        SQL = SQL + "Qtd20" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridItem(0) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridItem(3) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(4)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(5)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(6)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(7)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(8)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(9)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(10)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(11)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(12)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(13)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(14)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(15)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(16)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(17)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(18)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(19)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(20)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(21)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(22)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(23)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(24)) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
1000
    '---------------------------------------------------------
    DisplayItem
    '---------------------------------------------------------
    For A = 0 To 24
        TxtGridItem(A) = ""
    Next A
    LblSol.Visible = False
    TxtGridItem(0).SetFocus
End Sub
Private Sub OptOrdem_Click(Index As Integer)
    CmdVerTab_6_Click
End Sub
Private Sub DisplayItem()
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " 'UN' AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Pedido AS " + DBGridItem.Columns(3).DataField + ",  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.QtdTT AS " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd01 AS " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd02 AS " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd03 AS " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd04 AS " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd05 AS " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd06 AS " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd07 AS " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd08 AS " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd09 AS " + DBGridItem.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd10 AS " + DBGridItem.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd11 AS " + DBGridItem.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd12 AS " + DBGridItem.Columns(16).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd13 AS " + DBGridItem.Columns(17).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd14 AS " + DBGridItem.Columns(18).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd15 AS " + DBGridItem.Columns(19).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd16 AS " + DBGridItem.Columns(20).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd17 AS " + DBGridItem.Columns(21).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd18 AS " + DBGridItem.Columns(22).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd19 AS " + DBGridItem.Columns(23).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Qtd20 AS " + DBGridItem.Columns(24).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY SicSocResItemTmp.Produto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridSicSocResItem.Close
    On Error GoTo 0
    TblGridSicSocResItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridSicSocResItem
    If Not (TblGridSicSocResItem.EOF) Then TblGridSicSocResItem.MoveLast
'-------------------------------------------------------------------------------
    CmdItemScroll.Min = 1
    If TblGridSicSocResItem.RecordCount > 2 Then
       CmdItemScroll.Max = TblGridSicSocResItem.RecordCount
    Else
       CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdVerTab_1_Click()
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------
    ListaSocRes.Clear
    ListaSocResDemo.Clear
    ListaSocResDemoPre.Clear
    ListaNaoCotado.Clear
    TxtGridCotacaoCmb(2).Clear
    '---------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto AS Produto," + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS Nome," + Chr(13)
    SQL = SQL + " CadProduto.Capacidade AS Capacidade," + Chr(13)
    SQL = SQL + " 'UN' AS ConversorUnidade," + Chr(13)
    SQL = SQL + " CadProduto.ConversorFator AS ConversorFator," + Chr(13)
    SQL = SQL + " CadProduto.Unidade AS Unidade," + Chr(13)
    SQL = SQL + " SicSocResItemTmp.QtdTT AS Quantidade " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp , CadProduto" + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto = CadProduto.Codigo  " + Chr(13)
    SQL = SQL + " ORDER BY  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + Left(TblCons("Nome") + Space(50), 50) + " "
            Ms = Ms + TblCons("Produto") + " "
            Ms = Ms + Left(TblCons("Capacidade") + Space(12), 12)
            Ms = Ms + MFormat(TblCons("Quantidade"), "99999#.#") + " "
            Ms = Ms + TblCons("Unidade")
            SQL = "SELECT Registro FROM SicSocResTom WHERE Unitario > 0 AND Registro = " + MSqlStr(TxtRegistro) + " AND Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsOk = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsOk.EOF) Then
               ListaSocResDemo.AddItem (Ms)
            Else
               ListaNaoCotado.AddItem (Ms)
            End If
            Set TblConsOk = Nothing
            ListaSocRes.AddItem (Ms)
            TxtGridCotacaoCmb(2).AddItem (Left(TblCons("Nome") + Space(50), 50) + " " + TblCons("Produto"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdVerTab_3_Click()
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------
    ListaSocRes.Clear
    ListaSocResDemoPre.Clear
    ListaSocResDemo.Clear
    ListaNaoCotado.Clear
    TxtGridCotacaoCmb(2).Clear
    '---------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto AS Produto," + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS Nome," + Chr(13)
    SQL = SQL + " CadProduto.Capacidade AS Capacidade," + Chr(13)
    SQL = SQL + " 'UN' AS ConversorUnidade," + Chr(13)
    SQL = SQL + " CadProduto.ConversorFator AS ConversorFator," + Chr(13)
    SQL = SQL + " CadProduto.Unidade AS Unidade," + Chr(13)
    SQL = SQL + " SicSocResItemTmp.QtdTT AS Quantidade " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp , CadProduto" + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto = CadProduto.Codigo  " + Chr(13)
    SQL = SQL + " ORDER BY  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp.Produto" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + Left(TblCons("Nome") + Space(50), 50) + " "
            Ms = Ms + TblCons("Produto") + " "
            Ms = Ms + Left(TblCons("Capacidade") + Space(12), 12)
            Ms = Ms + MFormat(TblCons("Quantidade"), "99999#.#") + " "
            Ms = Ms + TblCons("Unidade")
            SQL = "SELECT Registro FROM SicSocResTom WHERE Unitario > 0 AND Registro = " + MSqlStr(TxtRegistro) + " AND Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsOk = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsOk.EOF) Then
               ListaSocResDemo.AddItem (Ms)
            Else
               ListaNaoCotado.AddItem (Ms)
            End If
            Set TblConsOk = Nothing
            ListaSocRes.AddItem (Ms)
            TxtGridCotacaoCmb(2).AddItem (Left(TblCons("Nome") + Space(50), 50) + " " + TblCons("Produto"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " RowId," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Fornecedor," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " QtdMin," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Frete," + Chr(13)
        SQL = SQL + " Encargos," + Chr(13)
        SQL = SQL + " DifIcms," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " Ordem" + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResCotTmp" + Chr(13)
        SQL = SQL + " ORDER BY Produto,Total"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           Ac = ""
           TblCons.MoveFirst
           While Not (TblCons.EOF)
               '-------------------------------------------------------------------------------
               SQL = "SELECT Registro " + Chr(13)
               SQL = SQL + " FROM  " + Chr(13)
               SQL = SQL + " SicSocResTom" + Chr(13)
               SQL = SQL + " WHERE " + Chr(13)
               SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
               SQL = SQL + " AND " + Chr(13)
               SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
               SQL = SQL + " AND " + Chr(13)
               SQL = SQL + " Fornecedor  = " + MSqlStr(TblCons("Fornecedor")) + Chr(13)
               Set TblConsResTom = AbreTabela.SqlSELECT(SQL)
               If TblConsResTom.EOF Then
                    SQL = "INSERT INTO SicSocResTom (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Fornecedor" + ", " + Chr(13)
                    SQL = SQL + "Produto" + ", " + Chr(13)
                    SQL = SQL + "Qtd" + ", " + Chr(13)
                    SQL = SQL + "QtdMin" + ", " + Chr(13)
                    SQL = SQL + "Unitario" + ", " + Chr(13)
                    SQL = SQL + "Frete" + ", " + Chr(13)
                    SQL = SQL + "Encargos" + ", " + Chr(13)
                    SQL = SQL + "Total" + ", " + Chr(13)
                    SQL = SQL + "DifIcms " + ", " + Chr(13)
                    SQL = SQL + "Ordem   " + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Fornecedor")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Produto")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("QtdMin")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("QtdMin")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Frete")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Encargos")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Total")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("DifIcms")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Ordem")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
               End If
               Set TblConsResTom = Nothing
               '-------------------------------------------------------------------------------
               If Ac <> TblCons("Produto") Then
                    Ac = TblCons("Produto")
                    Ordem = 1
                End If
                SQL = "UPDATE SicSocResCotTmp SET Ordem = " + MSqlNum(Ordem) + " WHERE RowId = " + MSqlStr(TblCons("RowId"))
                AbreTabela.SqlSELECT (SQL)
                Ordem = Ordem + 1
                TblCons.MoveNext
           Wend
        End If
        Set TblCons = Nothing
        ListaSocResDemoPre.Clear
        DoEvents
        If ListaSocResDemo.ListCount > 0 Then ListaSocResDemo.ListIndex = 0: ListaSocResDemo.TopIndex = 0
        Screen.MousePointer = 0
End Sub
Private Sub CmdVerTab_4_Click()
    ListaPrePedido.Clear
    ListaPrePedidoItem.Clear
    Screen.MousePointer = vbHourglass
    '-------------------------------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Fornecedor AS Fornecedor , " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome AS Nome , " + Chr(13)
    SQL = SQL + " Sum(SicSocResPedTmp.Total) AS Total " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResPedTmp" + " ," + Chr(13)
    SQL = SQL + " CadFornecedor"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
    SQL = SQL + " GROUP BY SicSocResPedTmp.Fornecedor,CadFornecedor.Nome " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Ms = Left(TblCons("Nome") + Space(60), 60) + " " + TblCons("Fornecedor") + "              "
            Ms = Ms + MFormat(TblCons("Total"), "999999#,##")
            ListaPrePedido.AddItem (Ms)
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
    If ListaPrePedido.ListCount > 0 Then ListaPrePedido.ListIndex = 0
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdVerTab_6_Click()
    Screen.MousePointer = vbHourglass
    CmdCotacao_Click (4)
    '---------------------------------------------------------
    ListaFornPro.Clear
    '-------------------------------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocCotFornItem.Fornecedor AS Fornecedor , " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome AS NomeFornecedor , " + Chr(13)
    SQL = SQL + " SicSocCotFornItem.Produto AS Produto , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS NomeProduto , " + Chr(13)
    SQL = SQL + " SicSocCotFornItem.Total AS Total , " + Chr(13)
    SQL = SQL + " SicSocCotForn.Data AS Data  " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocCotFornItem ," + Chr(13)
    SQL = SQL + " SicSocCotForn ," + Chr(13)
    SQL = SQL + " CadFornecedor ," + Chr(13)
    SQL = SQL + " CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocCotForn.Fornecedor = SicSocCotFornItem.Fornecedor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocCotForn.Fornecedor = SicSocCotFornItem.Fornecedor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocCotForn.Fornecedor = CadFornecedor.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocCotFornItem.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocCotFornItem.Produto IN(SELECT Produto FROM SicSocResItemTmp)"
    SQL = SQL + " ORDER BY Fornecedor , Produto" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Ac = ""
        While Not (TblCons.EOF)
            SQL = "SELECT Qtd FROM SicSocResPedTmp "
            SQL = SQL + " WHERE Fornecedor = " + MSqlStr(TblCons("Fornecedor"))
            SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsOk = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsOk.EOF) Then
               Qtd = TblConsOk("Qtd")
            Else
               Qtd = 0
            End If
            Set TblConsOk = Nothing
            '-------------------------------------------------------------------------------
            SQL = "SELECT Ordem FROM SicSocResCotTmp "
            SQL = SQL + " WHERE Fornecedor = " + MSqlStr(TblCons("Fornecedor"))
            SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsOk = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsOk.EOF) Then
               Ordem = TblConsOk("Ordem")
            Else
               Ordem = 0
            End If
            Set TblConsOk = Nothing
            If (OptOrdem(0).Value = True And Ordem = 1) Or OptOrdem(1).Value = True Or (OptOrdem(2).Value = True And Qtd > 0) Then
                Ms = ""
                Ms = Ms + MFormat(Ordem, "##") + " "
                If Ac <> TblCons("Fornecedor") Then
                    If Ac <> "" Then ListaFornPro.AddItem (String(150, "-"))
                    Ms = Ms + TblCons("Fornecedor") + " "
                    Ms = Ms + Left(TblCons("NomeFornecedor") + Space(28), 28) + " "
                Else
                    Ms = Ms + Space(37)
                End If
                Ac = TblCons("Fornecedor")
                Ms = Ms + MFormat(Qtd, "9999#") + " "
                Ms = Ms + TblCons("Produto") + " "
                Ms = Ms + Left(TblCons("NomeProduto") + Space(40), 40) + " "
                Ms = Ms + MFormat(TblCons("Total"), "999.99#,##") + " "
                Ms = Ms + Format(TblCons("Data"), "DD/MM/YY")
                ListaFornPro.AddItem (Ms)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridSicSocResItem.EOF) Then TblGridSicSocResItem.MoveFirst
    CmdItemFirst.SetFocus
'-------------------------------------------------------------------------------
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridSicSocResItem.BOF Then TblGridSicSocResItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridSicSocResItem.MoveFirst
    CmdItemPrevious.SetFocus
'-------------------------------------------------------------------------------
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridSicSocResItem.EOF Then TblGridSicSocResItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridSicSocResItem.MoveLast
    CmdItemNext.SetFocus
'-------------------------------------------------------------------------------
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridSicSocResItem.EOF) Then TblGridSicSocResItem.MoveLast
    CmdItemLast.SetFocus
'-------------------------------------------------------------------------------
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    TblGridSicSocResItem.AbsolutePosition = CmdItemScroll.Value
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
   On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 24
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
 End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 24
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    LblSol.Visible = True
    LblSol.Caption = "     PRODUTO  DESCRIÇÃO                                          UN      TOTAL"
    LblSol.Caption = LblSol.Caption + vbCrLf
    LblSol.Caption = LblSol.Caption + "      " + DBGridItem.Columns(0) + "  "
    LblSol.Caption = LblSol.Caption + Left(DBGridItem.Columns(1) + Space(50), 50) + " "
    LblSol.Caption = LblSol.Caption + DBGridItem.Columns(2) + " "
    LblSol.Caption = LblSol.Caption + Right(Space(10) + DBGridItem.Columns(3), 10)
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    '----------------------------------------------------------------------------------
    If Index = 0 Or Index = 24 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridItem(Index).SelStart = 0
    TxtGridItem(Index).SelLength = Len(TxtGridItem(Index))
    TxtGridItem(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridItem(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollItem.Value = ScrollPosicao
    FraItemNavega.Left = -ScrollItem.Value
End Sub
Private Sub TxtGridItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Or Index = 24 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridItem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridItem(Index)
            If Index = 0 Then FrmGridCadProduto.Show
            If Index = 24 Then FrmGridPedido.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridItem(5).SetFocus: Exit Sub
        If Index = MaxEmpr + 4 Then
            CmdItem(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(24) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'NomeComplementar
    Masc(2) = ""                        'ConversorUnidade
    Masc(3) = "##########"              'Pedido
    Masc(4) = "99999#,#"                'QtdTT
    Masc(5) = "99999#,#"                'Qtd01
    Masc(6) = "99999#,#"                'Qtd02
    Masc(7) = "99999#,#"                'Qtd03
    Masc(8) = "99999#,#"                'Qtd04
    Masc(9) = "99999#,#"                'Qtd05
    Masc(10) = "99999#,#"               'Qtd06
    Masc(11) = "99999#,#"               'Qtd07
    Masc(12) = "99999#,#"               'Qtd08
    Masc(13) = "99999#,#"               'Qtd09
    Masc(14) = "99999#,#"               'Qtd10
    Masc(15) = "99999#,#"               'Qtd11
    Masc(16) = "99999#,#"               'Qtd12
    Masc(17) = "99999#,#"               'Qtd13
    Masc(18) = "99999#,#"               'Qtd14
    Masc(19) = "99999#,#"               'Qtd15
    Masc(20) = "99999#,#"               'Qtd16
    Masc(21) = "99999#,#"               'Qtd17
    Masc(22) = "99999#,#"               'Qtd18
    Masc(23) = "99999#,#"               'Qtd29
    Masc(24) = "99999#,#"               'Qtd20

    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 24
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Produto AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " 'UN' AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Pedido AS " + DBGridItem.Columns(3).DataField + ",  " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.QtdTT AS " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd01 AS " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd02 AS " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd03 AS " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd04 AS " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd05 AS " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd06 AS " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd07 AS " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd08 AS " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd09 AS " + DBGridItem.Columns(13).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd10 AS " + DBGridItem.Columns(14).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd11 AS " + DBGridItem.Columns(15).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd12 AS " + DBGridItem.Columns(16).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd13 AS " + DBGridItem.Columns(17).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd14 AS " + DBGridItem.Columns(18).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd15 AS " + DBGridItem.Columns(19).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd16 AS " + DBGridItem.Columns(20).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd17 AS " + DBGridItem.Columns(21).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd18 AS " + DBGridItem.Columns(22).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd19 AS " + DBGridItem.Columns(23).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Qtd20 AS " + DBGridItem.Columns(24).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " SicSocResItemTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  SicSocResItemTmp.Produto = " + AspTip + TxtGridItem(Index) + AspTip        'Não Excluir Localização do Item no Tmp
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 24
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridItem(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridItem(A): Mascara: TxtGridItem(A) = MascRet
                        End If
                    Else
                        TxtGridItem(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * From CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridItem(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                     MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                     TxtGridItem(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("NomeComplementar")
                    TxtGridItem(Index + 2) = "UN"
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 3 And MVal(TxtGridItem(Index)) <> 0 Then
            SQL = "SELECT Data From SicPed " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Registro = " + AspTip + TxtGridItem(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
        End If
        If Index >= 5 Then
           Tot = 0
           For A = 5 To 24
               Tot = Tot + MVal(TxtGridItem(A))
           Next A
           TxtGridItem(4) = MFormat(Tot, "9999999#,#")
        End If
    End If
End Sub

'-------------------------------------------------------------------------------
'******************* Cotacao *******************************
'-------------------------------------------------------------------------------
Private Sub CmdCotacao_GotFocus(Index As Integer)
    ScrollCotacao.Value = 0
    FraCotacaoNavega.Left = 0
End Sub
Private Sub CmdCotacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdCotacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCotacao(Index).SetFocus
End Sub
Private Sub CmdCotacao_Click(Index As Integer)
   If ColunaCotacaoSel = "" Then ColunaCotacaoSel = "Fornecedor"
   If Index = 4 Then
        Screen.MousePointer = vbHourglass
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " RowId," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Fornecedor," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " QtdMin," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Frete," + Chr(13)
        SQL = SQL + " Encargos," + Chr(13)
        SQL = SQL + " DifIcms," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " Ordem" + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResCotTmp" + Chr(13)
        SQL = SQL + " ORDER BY Produto,Total"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           Ac = ""
           TblCons.MoveFirst
           While Not (TblCons.EOF)
               '-------------------------------------------------------------------------------
               SQL = "SELECT Registro " + Chr(13)
               SQL = SQL + " FROM  " + Chr(13)
               SQL = SQL + " SicSocResTom" + Chr(13)
               SQL = SQL + " WHERE " + Chr(13)
               SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
               SQL = SQL + " AND " + Chr(13)
               SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
               SQL = SQL + " AND " + Chr(13)
               SQL = SQL + " Fornecedor  = " + MSqlStr(TblCons("Fornecedor")) + Chr(13)
               Set TblConsResTom = AbreTabela.SqlSELECT(SQL)
               If TblConsResTom.EOF Then
                    SQL = "INSERT INTO SicSocResTom (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Fornecedor" + ", " + Chr(13)
                    SQL = SQL + "Produto" + ", " + Chr(13)
                    SQL = SQL + "Qtd" + ", " + Chr(13)
                    SQL = SQL + "QtdMin" + ", " + Chr(13)
                    SQL = SQL + "Unitario" + ", " + Chr(13)
                    SQL = SQL + "Frete" + ", " + Chr(13)
                    SQL = SQL + "Encargos" + ", " + Chr(13)
                    SQL = SQL + "Total" + ", " + Chr(13)
                    SQL = SQL + "DifIcms " + ", " + Chr(13)
                    SQL = SQL + "Ordem   " + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Fornecedor")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Produto")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("QtdMin")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("QtdMin")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Frete")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Encargos")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Total")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("DifIcms")) + "," + Chr(13)
                    SQL = SQL + MSqlNum(TblCons("Ordem")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
               End If
               Set TblConsResTom = Nothing
               '-------------------------------------------------------------------------------
               If Ac <> TblCons("Produto") Then
                    Ac = TblCons("Produto")
                    Ordem = 1
                End If
                SQL = "UPDATE SicSocResCotTmp SET Ordem = " + MSqlNum(Ordem) + " WHERE RowId = " + MSqlStr(TblCons("RowId"))
                AbreTabela.SqlSELECT (SQL)
                Ordem = Ordem + 1
                TblCons.MoveNext
           Wend
        End If
        Set TblCons = Nothing
        '-------------------------------------------------------------------------------
        DisplayItem
        Screen.MousePointer = 0
        GoTo 1000
    End If
    If Index = 3 Then
       ImportarTomada
       Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Fornecedor AS " + DBGridCotacao.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedor.Nome AS " + DBGridCotacao.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Produto AS " + DBGridCotacao.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome AS " + DBGridCotacao.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " 'UN' AS " + DBGridCotacao.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.QtdMin AS " + DBGridCotacao.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Unitario AS " + DBGridCotacao.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Frete AS " + DBGridCotacao.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Encargos AS " + DBGridCotacao.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Total AS " + DBGridCotacao.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.DifIcms AS " + DBGridCotacao.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Ordem AS " + DBGridCotacao.Columns(11).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResCotTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto" + " ," + Chr(13)
        SQL = SQL + " CadFornecedor"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Produto = CadProduto.Codigo " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
        '---------------------------------------------------------
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaCotacaoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaCotacaoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",SicSocResCotTmp.Fornecedor,SicSocResCotTmp.Produto"
        Else
            SQL = SQL + " ORDER BY SicSocResCotTmp.Fornecedor,SicSocResCotTmp.Produto"
        End If
        '---------------------------------------------------------

        On Error Resume Next
        TblGridSicSocResCot.Close
        On Error GoTo 0
        TblGridSicSocResCot.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridCotacao.DataSource = TblGridSicSocResCot
        If Not (TblGridSicSocResCot.EOF) Then TblGridSicSocResCot.MoveFirst
        '---------------------------------------------------------
        CmdCotacaoDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridCotacao(0) = "" Then
        TxtGridCotacao(0).SetFocus
        Exit Sub
    End If
    If TxtGridCotacao(0) = "" Then TxtGridCotacao(0).SetFocus: Exit Sub                'Fornecedor
    If TxtGridCotacao(1) = "" Then TxtGridCotacao(1).SetFocus: Exit Sub                'NomeFornecedor
    If TxtGridCotacaoCmb(2) = "" Then TxtGridCotacaoCmb(2).SetFocus: Exit Sub          'Produto
    If TxtGridCotacao(3) = "" Then TxtGridCotacao(3).SetFocus: Exit Sub                'NomeProduto
    If TxtGridCotacao(4) = "" Then TxtGridCotacao(4).SetFocus: Exit Sub                'ConversorUnidade
    If TxtGridCotacao(5) = "" Then TxtGridCotacao(5) = "1": Exit Sub                   'QtdMin
    If TxtGridCotacao(6) = "" Then TxtGridCotacao(6).SetFocus: Exit Sub                'Unitario
    If TxtGridCotacao(7) = "" Then TxtGridCotacao(7) = "0"                             'Frete
    If TxtGridCotacao(8) = "" Then TxtGridCotacao(8) = "0"                             'Encargos
    If TxtGridCotacao(9) = "" Then TxtGridCotacao(9).SetFocus: Exit Sub                'Total
    If TxtGridCotacao(10) = "" Then TxtGridCotacao(10) = "0"                           'DifIcms
    If TxtGridCotacao(11) = "" Then TxtGridCotacao(11) = "0"                           'Ordem
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = "DELETE SicSocResCotTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Fornecedor = " + AspTip + TxtGridCotacao(0) + AspTip
    SQL = SQL + "AND " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridCotacaoCmb(2) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO SicSocResCotTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Fornecedor" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "QtdMin" + ", " + Chr(13)
        SQL = SQL + "Unitario" + ", " + Chr(13)
        SQL = SQL + "Frete" + ", " + Chr(13)
        SQL = SQL + "Encargos" + ", " + Chr(13)
        SQL = SQL + "Total" + ", " + Chr(13)
        SQL = SQL + "DifIcms " + ", " + Chr(13)
        SQL = SQL + "Ordem   " + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridCotacao(0) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridCotacaoCmb(2) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(5)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(6)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(7)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(8)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(9)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(10)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridCotacao(11)) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
1000
    '---------------------------------------------------------
    DisplayCotacao
    '---------------------------------------------------------
    For A = 0 To 11
        If A = 2 Then TxtGridCotacaoCmb(A) = ""
        If A <> 2 Then TxtGridCotacao(A) = ""
    Next A
    If TxtGridCotacao(0).Enabled = True Then TxtGridCotacao(0).SetFocus
End Sub
Private Sub CmdTomadaPadraoSair_Click()
    FraTomadaPadrao.Visible = False
    ListaTomadaPadrao.Clear
    TabNavegacao.Tab = 2
    CmdTomadaPadrao.SetFocus
    CmdOkEfetivar.Visible = True
    CmdImprimir.Visible = True
End Sub
Private Sub CmdTomadaPadraoGravar_Click()
    Screen.MousePointer = vbHourglass
    '-------------------------------------------------------------------------------*****************************************************************
    SQL = "SELECT Produto,QtdTT FROM SicSocResItemTmp " + Chr(13)
    Set TblConsProd = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsProd.EOF) Then
        TblConsProd.MoveFirst
        While Not (TblConsProd.EOF)
            Produto = TblConsProd("Produto")
            QtdTT = TblConsProd("QtdTT")
            For A = 0 To ListaTomadaPadrao.ListCount - 1
                If ListaTomadaPadrao.Selected(A) = True Then
                    Fornecedor = Left(ListaTomadaPadrao.List(A), 7)
                    '-------------------------------------------------------------------------------*********************************************************
                    SQL = "SELECT * FROM SicSocResCotTmp " + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Fornecedor = " + AspTip + Fornecedor + AspTip
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Produto = " + MSqlStr(Produto)
                    Set TblConsCotacao = AbreTabela.SqlSELECT(SQL)
                    If TblConsCotacao.EOF Then
                        SQL = "SELECT * FROM SicSocCotFornItem " + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Fornecedor = " + AspTip + Fornecedor + AspTip
                        SQL = SQL + " AND " + Chr(13)
                        SQL = SQL + " Produto = " + MSqlStr(Produto)
                        Set TblConsPadrao = AbreTabela.SqlSELECT(SQL)
                        '-------------------------------------------------------------------------------*********************************************************
                        If Not (TblConsPadrao.EOF) Then
                            SQL = "SELECT Registro FROM SicSocResTom " + Chr(13)
                            SQL = SQL + " WHERE " + Chr(13)
                            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
                            SQL = SQL + " AND " + Chr(13)
                            SQL = SQL + " Fornecedor = " + AspTip + Fornecedor + AspTip
                            SQL = SQL + " AND " + Chr(13)
                            SQL = SQL + " Produto = " + MSqlStr(Produto)
                            Set TblConsTomada = AbreTabela.SqlSELECT(SQL)
                            If TblConsTomada.EOF Then
                                SQL = "INSERT INTO SicSocResTom (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Fornecedor" + ", " + Chr(13)
                                SQL = SQL + "Produto" + ", " + Chr(13)
                                SQL = SQL + "Qtd" + ", " + Chr(13)
                                SQL = SQL + "QtdMin" + ", " + Chr(13)
                                SQL = SQL + "Unitario" + ", " + Chr(13)
                                SQL = SQL + "Frete" + ", " + Chr(13)
                                SQL = SQL + "Encargos" + ", " + Chr(13)
                                SQL = SQL + "Total" + ", " + Chr(13)
                                SQL = SQL + "DifIcms" + ", " + Chr(13)
                                SQL = SQL + "Ordem" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                                SQL = SQL + MSqlStr(Fornecedor) + ", " + Chr(13)
                                SQL = SQL + MSqlStr(Produto) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(1) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(QtdTT) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Unitario")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Frete")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Encargos")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Total")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("DifIcms")) + ", " + Chr(13)
                                SQL = SQL + MSqlStr("0") + ") " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsTomada = Nothing
                        End If
                        Set TblConsPadrao = Nothing
                    End If
                    Set TblConsCotacao = Nothing
                End If
            Next A
            TblConsProd.MoveNext
        Wend
    End If
    Screen.MousePointer = 0
    FraTomadaPadrao.Visible = False
    ListaTomadaPadrao.Clear
    TabNavegacao.Tab = 2
    CmdCotacao_Click (3)
    CmdOkEfetivar.Visible = True
    CmdImprimir.Visible = True
End Sub
Private Sub CmdTomadaPadrao_Click()
    Me.Hide
    Msg = MsgBox("Deseja Gerar Tomada de Preços Baseado no Padrão de Fornecedores ???", vbQuestion + vbYesNo, "Atenção!")
     If Msg = vbYes Then
        If CaminhoCliente <> "SAVEG" Then
            Msg = MsgBox("Substituir os Preços Cotados pelo estabelecido na Tabela Padrão ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        Else
            Msg = vbYes
        End If
        Me.Show
        DoEvents
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            '-------------------------------------------------------------------------------
            SQL = "SELECT Produto,QtdTT FROM SicSocResItemTmp"
            Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsProduto.EOF) Then
               TblConsProduto.MoveFirst
               While Not (TblConsProduto.EOF)
                    SQL = "SELECT * FROM SicSocCotFornItem"
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Produto =  " + MSqlStr(TblConsProduto("Produto")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Unitario > 0 "
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Total > 0 "
                    Set TblConsPadrao = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsPadrao.EOF) Then
                        TblConsPadrao.MoveFirst
                        While Not (TblConsPadrao.EOF)
                            SQL = "SELECT * FROM  " + Chr(13)
                            SQL = SQL + " SicSocResCotTmp " + Chr(13)
                            SQL = SQL + " WHERE " + Chr(13)
                            SQL = SQL + " Fornecedor =  " + MSqlStr(TblConsPadrao("Fornecedor")) + Chr(13)
                            SQL = SQL + " AND " + Chr(13)
                            SQL = SQL + " Produto =  " + MSqlStr(TblConsProduto("Produto")) + Chr(13)
                            Set TblConsCotacao = AbreTabela.SqlSELECT(SQL)
                            If TblConsCotacao.EOF Then
                                SQL = "INSERT INTO SicSocResCotTmp (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Fornecedor" + ", " + Chr(13)
                                SQL = SQL + "Produto" + ", " + Chr(13)
                                SQL = SQL + "QtdMin" + ", " + Chr(13)
                                SQL = SQL + "Unitario" + ", " + Chr(13)
                                SQL = SQL + "Frete" + ", " + Chr(13)
                                SQL = SQL + "Encargos" + ", " + Chr(13)
                                SQL = SQL + "Total" + ", " + Chr(13)
                                SQL = SQL + "DifIcms " + ", " + Chr(13)
                                SQL = SQL + "Ordem   " + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                                SQL = SQL + AspTip + TblConsPadrao("Fornecedor") + AspTip + ", " + Chr(13)
                                SQL = SQL + AspTip + TblConsProduto("Produto") + AspTip + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsProduto("QtdTT")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Unitario")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Frete")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Encargos")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("Total")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(TblConsPadrao("DifIcms")) + ", " + Chr(13)
                                SQL = SQL + MSqlNum(0) + ") " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            Set TblConsCotacao = Nothing
                            TblConsPadrao.MoveNext
                        Wend
                        Set TblConsPadrao = Nothing
                    End If
                    Set TblConsPadrao = Nothing
                    TblConsProduto.MoveNext
                Wend
            End If
            Set TblConsProduto = Nothing
            '-------------------------------------------------------------------------------
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " Fornecedor, " + Chr(13)
            SQL = SQL + " Produto  " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResCotTmp" + Chr(13)
            SQL = SQL + " ORDER BY Fornecedor,Produto"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                  SQL = "SELECT * FROM  " + Chr(13)
                  SQL = SQL + " SicSocCotFornItem " + Chr(13)
                  SQL = SQL + " WHERE " + Chr(13)
                  SQL = SQL + " Fornecedor =  " + MSqlStr(TblCons("Fornecedor")) + Chr(13)
                  SQL = SQL + " AND " + Chr(13)
                  SQL = SQL + " Produto =  " + MSqlStr(TblCons("Produto")) + Chr(13)
                  Set TblConsPadrao = AbreTabela.SqlSELECT(SQL)
                  If Not (TblConsPadrao.EOF) Then
                        SQL = "UPDATE SicSocResCotTmp SET " + Chr(13)
                        SQL = SQL + " Unitario = " + MSqlNum(TblConsPadrao("Unitario")) + ", " + Chr(13)
                        SQL = SQL + " Frete = " + MSqlNum(TblConsPadrao("Frete")) + ", " + Chr(13)
                        SQL = SQL + " Encargos = " + MSqlNum(TblConsPadrao("Encargos")) + ", " + Chr(13)
                        SQL = SQL + " Total = " + MSqlNum(TblConsPadrao("Total")) + ", " + Chr(13)
                        SQL = SQL + " DifIcms  = " + MSqlNum(TblConsPadrao("DifIcms")) + "  " + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Fornecedor =  " + MSqlStr(TblCons("Fornecedor")) + Chr(13)
                        SQL = SQL + " AND " + Chr(13)
                        SQL = SQL + " Produto =  " + MSqlStr(TblCons("Produto")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Set TblConsPadrao = Nothing
                   TblCons.MoveNext
               Wend
            End If
            Set TblCons = Nothing
            '---------------------------------------------------------
            SQL = "DELETE SicSocCotFornItem" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " Unitario = 0 OR Total= 0"
            AbreTabela.SqlSELECT (SQL)
            '---------------------------------------------------------
            DisplayCotacao
            '---------------------------------------------------------
            Screen.MousePointer = 0
            Exit Sub
        End If
        '-------------------------------------------------------------------------------
        CmdOkEfetivar.Visible = False
        CmdImprimir.Visible = False
        FraTomadaPadrao.Visible = True
        ListaTomadaPadrao.Clear
        Screen.MousePointer = vbHourglass
        '-------------------------------------------------------------------------------
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocCotForn.Fornecedor AS Fornecedor , " + Chr(13)
        SQL = SQL + " CadFornecedor.Nome AS NomeFornecedor , " + Chr(13)
        SQL = SQL + " CadFornecedor.CnpjCpf AS CnpjCpf , " + Chr(13)
        SQL = SQL + " SicSocCotForn.Data AS Data  " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocCotForn ," + Chr(13)
        SQL = SQL + " CadFornecedor  " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocCotForn.Fornecedor = CadFornecedor.Codigo " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSocCotForn.Fornecedor IN(SELECT Fornecedor FROM SicSocCotFornItem" + Chr(13)
        SQL = SQL + "                             WHERE" + Chr(13)
        SQL = SQL + "                             Produto IN (SELECT Produto FROM SicSocResItemTmp)" + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        SQL = SQL + " ORDER BY CadFornecedor.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Ms = TblCons("Fornecedor") + " " + Left(TblCons("NomeFornecedor") + Space(40), 40) + " "
                Ms = Ms + Left(TblCons("CnpjCpf") + Space(18), 18) + "     "
                Ms = Ms + Format(TblCons("Data"), "DD/MM/YYYY")
                ListaTomadaPadrao.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        Screen.MousePointer = 0
    End If
End Sub
Private Sub ImportarTomada()
    '-------------------------------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '-------------------------------------------------------------------------------
    Arquivo.BeginTrans
    '-------------------------------------------------------------------------------
    SQL = "DELETE SicSocResCotTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " (Fornecedor,Produto) IN ( " + Chr(13)
    SQL = SQL + "             SELECT " + Chr(13)
    SQL = SQL + "             Fornecedor, " + Chr(13)
    SQL = SQL + "             Produto " + Chr(13)
    SQL = SQL + "             FROM " + Chr(13)
    SQL = SQL + "             SicSocResTom " + Chr(13)
    SQL = SQL + "             WHERE " + Chr(13)
    SQL = SQL + "             Registro=" + MSqlStr(TxtRegistro)
    SQL = SQL + "             )"
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------
    SQL = "INSERT INTO SicSocResCotTmp (" + Chr(13)
    SQL = SQL + " Registro" + ", " + Chr(13)
    SQL = SQL + " Fornecedor" + ", " + Chr(13)
    SQL = SQL + " Produto" + ", " + Chr(13)
    SQL = SQL + " QtdMin" + ", " + Chr(13)
    SQL = SQL + " Unitario" + ", " + Chr(13)
    SQL = SQL + " Frete" + ", " + Chr(13)
    SQL = SQL + " Encargos" + ", " + Chr(13)
    SQL = SQL + " Total" + ", " + Chr(13)
    SQL = SQL + " DifIcms" + ", " + Chr(13)
    SQL = SQL + " Ordem" + ") " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Registro" + ", " + Chr(13)
    SQL = SQL + " Fornecedor" + ", " + Chr(13)
    SQL = SQL + " Produto" + ", " + Chr(13)
    SQL = SQL + " QtdMin" + ", " + Chr(13)
    SQL = SQL + " Unitario" + ", " + Chr(13)
    SQL = SQL + " Frete" + ", " + Chr(13)
    SQL = SQL + " Encargos" + ", " + Chr(13)
    SQL = SQL + " Total" + ", " + Chr(13)
    SQL = SQL + " DifIcms" + ", " + Chr(13)
    SQL = SQL + MSqlStr("0") + "  " + Chr(13)
    SQL = SQL + " FROM SicSocResTom" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Total > 0"
    SQL = SQL + " AND Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------
    Arquivo.CommitTrans
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
    '-------------------------------------------------------------------------------
    DisplayCotacao
    '-------------------------------------------------------------------------------
    For A = 0 To 11
        If A = 2 Then TxtGridCotacaoCmb(A) = ""
        If A <> 2 Then TxtGridCotacao(A) = ""
    Next A
    If CaminhoCliente = "SAVEG" Then CmdTomadaPadrao_Click
    On Error Resume Next
    CmdCotacao(0).SetFocus
End Sub
Private Sub DisplayCotacao()
'-------------------------------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Fornecedor AS " + DBGridCotacao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome AS " + DBGridCotacao.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Produto AS " + DBGridCotacao.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS " + DBGridCotacao.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " 'UN' AS " + DBGridCotacao.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.QtdMin AS " + DBGridCotacao.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Unitario AS " + DBGridCotacao.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Frete AS " + DBGridCotacao.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Encargos AS " + DBGridCotacao.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Total AS " + DBGridCotacao.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.DifIcms AS " + DBGridCotacao.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Ordem AS " + DBGridCotacao.Columns(11).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResCotTmp" + " ," + Chr(13)
    SQL = SQL + " CadFornecedor" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY SicSocResCotTmp.Fornecedor,SicSocResCotTmp.Produto"
'-------------------------------------------------------------------------------
    On Error Resume Next
    TblGridSicSocResCot.Close
    On Error GoTo 0
    TblGridSicSocResCot.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCotacao.DataSource = TblGridSicSocResCot
    If Not (TblGridSicSocResCot.EOF) Then TblGridSicSocResCot.MoveLast
'-------------------------------------------------------------------------------
    CmdCotacaoScroll.Min = 1
    If TblGridSicSocResCot.RecordCount > 2 Then
       CmdCotacaoScroll.Max = TblGridSicSocResCot.RecordCount
    Else
       CmdCotacaoScroll.Max = 2
    End If
    CmdCotacaoScroll.Value = CmdCotacaoScroll.Max
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdCotacaoFirst_Click()
    On Error Resume Next
    If Not (TblGridSicSocResCot.EOF) Then TblGridSicSocResCot.MoveFirst
    CmdCotacaoFirst.SetFocus
'-------------------------------------------------------------------------------
    CmdCotacaoScroll.Min = 1
    CmdCotacaoScroll.Value = 1
    CmdCotacaoDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdCotacaoPrevious_Click()
    On Error Resume Next
    If Not TblGridSicSocResCot.BOF Then TblGridSicSocResCot.MovePrevious
    If DBGridCotacao.Row < 0 Then TblGridSicSocResCot.MoveFirst
    CmdCotacaoPrevious.SetFocus
'-------------------------------------------------------------------------------
    If CmdCotacaoScroll.Value > CmdCotacaoScroll.Min Then CmdCotacaoScroll.Value = CmdCotacaoScroll.Value - 1
    CmdCotacaoDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdCotacaoNext_Click()
    On Error Resume Next
    If Not TblGridSicSocResCot.EOF Then TblGridSicSocResCot.MoveNext
    If DBGridCotacao.Row < 0 Then TblGridSicSocResCot.MoveLast
    CmdCotacaoNext.SetFocus
'-------------------------------------------------------------------------------
    If CmdCotacaoScroll.Value > CmdCotacaoScroll.Min Then CmdCotacaoScroll.Value = CmdCotacaoScroll.Value + 1
    CmdCotacaoDisp
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdCotacaoLast_Click()
    On Error Resume Next
    If Not (TblGridSicSocResCot.EOF) Then TblGridSicSocResCot.MoveLast
    CmdCotacaoLast.SetFocus
'-------------------------------------------------------------------------------
    CmdCotacaoScroll.Min = 1
    CmdCotacaoScroll.Value = CmdCotacaoScroll.Max
'-------------------------------------------------------------------------------
End Sub
Private Sub CmdCotacaoScroll_Scroll()
    On Error Resume Next
    TblGridSicSocResCot.AbsolutePosition = CmdCotacaoScroll.Value
    CmdCotacaoDisp
End Sub
Private Sub CmdCotacaoDisp()
   On Error Resume Next
    ColunaCotacaoSel = DBGridCotacao.Columns(DBGridCotacao.SelStartCol).DataField
    CmdCotacao(2).ToolTipText = "Classificar por " + ColunaCotacaoSel
    On Error Resume Next
    For A = 0 To 11
        If A = 2 Then
            TxtGridCotacaoCmb(A) = DBGridCotacao.Columns(A)
        Else
            TxtGridCotacao(A) = DBGridCotacao.Columns(A)
        End If
    Next A
 End Sub
Private Sub DBGridCotacao_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaCotacaoSel = DBGridCotacao.Columns(DBGridCotacao.SelStartCol).DataField
    CmdCotacao(2).ToolTipText = "Classificar por " + ColunaCotacaoSel
    On Error Resume Next
    For A = 0 To 11
        If A = 2 Then
            TxtGridCotacaoCmb(A) = DBGridCotacao.Columns(A)
        Else
            TxtGridCotacao(A) = DBGridCotacao.Columns(A)
        End If
    Next A
    TxtGridCotacao(0).SetFocus
End Sub
Private Sub TxtGridCotacaoCmb_DropDown(Index As Integer)
    TxtGridCotacaoCmb(2).Width = 4500
    TxtGridCotacaoCmb(2).FontName = "Lucida Console"
    TxtGridCotacaoCmb(2).Font.Size = 6
End Sub
Private Sub TxtGridCotacaoCmb_GotFocus(Index As Integer)
    If Index = 2 Then
        MensStatusBar "[F1]-Grid"
        '---------------------------------------------------------
        TxtGridCotacaoCmb(Index).SelStart = 0
        TxtGridCotacaoCmb(Index).SelLength = Len(TxtGridCotacaoCmb(Index))
        TxtGridCotacaoCmb(Index).BackColor = &H80000016
        ScrollPosicao = 0
        For A = 0 To Index
            If A = 2 Then
                ScrollPosicao = ScrollPosicao + DBGridCotacao.Columns(2).Width
            Else
                ScrollPosicao = ScrollPosicao + TxtGridCotacao(A).Width
            End If
        Next A
        ScrollPosicao = ScrollPosicao - 8000
        If ScrollPosicao < 0 Then ScrollPosicao = 0
        ScrollCotacao.Value = ScrollPosicao
        FraCotacaoNavega.Left = -ScrollCotacao.Value
    End If
End Sub
Private Sub TxtGridCotacaoCmb_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 2 Then TxtGridCotacao(5).SetFocus: Exit Sub
        Exit Sub
    End If
End Sub
Private Sub TxtGridCotacaoCmb_Click(Index As Integer)
    TxtGridCotacaoCmb(2) = Right(TxtGridCotacaoCmb(2).List(TxtGridCotacaoCmb(2).ListIndex), 7)
    TxtGridCotacaoCmb(2).Width = DBGridCotacao.Columns(2).Width
    TxtGridCotacaoCmb(2).FontName = "Arial"
    TxtGridCotacaoCmb(2).Font.Size = 8
End Sub
Private Sub TxtGridCotacaoCmb_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCotacaoCmb(Index) = ""
            FocoPoint = True
            FocoCmbPoint = True
            Set FocoCmb = Me.TxtGridCotacaoCmb(Index)
            FrmGridCadProduto.Show
            Exit Sub
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridCotacaoCmb_LostFocus(Index As Integer)
    TxtGridCotacaoCmb(2).Width = DBGridCotacao.Columns(2).Width
    TxtGridCotacaoCmb(2).FontName = "Arial"
    TxtGridCotacaoCmb(2).Font.Size = 8
    Dim Masc(11) As String
    Masc(0) = "#####-#"                 'Fornecedor
    Masc(1) = ""                        'Nome
    Masc(2) = "#####-#"                 'Produto
    Masc(3) = ""                        'Nome
    Masc(4) = ""                        'ConversorUnidade
    Masc(5) = "9999999#,#"              'QtdMin
    Masc(6) = "999999999#,##"           'Unitario
    Masc(7) = "99#,#"                   'Frete
    Masc(8) = "99999#.##"               'Encargos
    Masc(9) = "999999999#,##"           'Total
    Masc(10) = "99#,##"                 'DifIcms
    Masc(11) = "99#"                    'Ordem
    TxtGridCotacaoCmb(Index).BackColor = &H80000018
    MensStatusBar ""
    If Index = 2 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCotacaoCmb(Index): Mascara: TxtGridCotacaoCmb(Index) = MascRet
        End If
    
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Fornecedor AS " + DBGridCotacao.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedor.Nome AS " + DBGridCotacao.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Produto AS " + DBGridCotacao.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome AS " + DBGridCotacao.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " 'UN' AS " + DBGridCotacao.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.QtdMin AS " + DBGridCotacao.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Unitario AS " + DBGridCotacao.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Frete AS " + DBGridCotacao.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Encargos AS " + DBGridCotacao.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Total AS " + DBGridCotacao.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.DifIcms AS " + DBGridCotacao.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Ordem AS " + DBGridCotacao.Columns(11).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResCotTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto" + " ," + Chr(13)
        SQL = SQL + " CadFornecedor"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Produto = CadProduto.Codigo " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SicSocResCotTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
        SQL = SQL + " AND  SicSocResCotTmp.Fornecedor = " + AspTip + TxtGridCotacao(0) + AspTip
        SQL = SQL + " AND  SicSocResCotTmp.Produto = " + AspTip + TxtGridCotacaoCmb(2) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            For A = 0 To 11
                If A = 2 Then
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCotacaoCmb(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCotacaoCmb(A): Mascara: TxtGridCotacaoCmb(A) = MascRet
                        End If
                    Else
                        TxtGridCotacaoCmb(A) = ""
                    End If
                Else
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCotacao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCotacao(A): Mascara: TxtGridCotacao(A) = MascRet
                        End If
                    Else
                        TxtGridCotacao(A) = ""
                    End If
                End If
            Next A
        End If
        SQL = "SELECT Nome FROM CadProduto " + Chr(13)
        SQL = SQL + "WHERE " + Chr(13)
        SQL = SQL + "Codigo = " + AspTip + TxtGridCotacaoCmb(Index) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
             MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
             TxtGridCotacaoCmb(Index).SetFocus
             Set TblCons = Nothing
             Exit Sub
        Else
            TxtGridCotacao(Index + 1) = TblCons("Nome")
            TxtGridCotacao(Index + 2) = "UN"
            Set TblCons = Nothing
        End If
    End If
    
    For A = 0 To TxtGridCotacaoCmb(2).ListCount - 0
      j = j
    Next A
 
End Sub
Private Sub TxtGridCotacao_GotFocus(Index As Integer)
   '----------------------------------------------------------------------------------
     If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridCotacao(Index).SelStart = 0
    TxtGridCotacao(Index).SelLength = Len(TxtGridCotacao(Index))
    TxtGridCotacao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
            If A = 2 Then
                ScrollPosicao = ScrollPosicao + DBGridCotacao.Columns(2).Width
            Else
                ScrollPosicao = ScrollPosicao + TxtGridCotacao(A).Width
            End If
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCotacao.Value = ScrollPosicao
    FraCotacaoNavega.Left = -ScrollCotacao.Value
End Sub
Private Sub TxtGridCotacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Or Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCotacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCotacao(Index)
            If Index = 0 Then FrmGridCadFornecedor.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridCotacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridCotacao(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridCotacaoCmb(2).SetFocus: Exit Sub
        If Index = 2 Then TxtGridCotacao(6).SetFocus: Exit Sub
        If Index = 10 Then
            CmdCotacao(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridCotacao_LostFocus(Index As Integer)
    Dim Masc(11) As String
    Masc(0) = "#####-#"                 'Fornecedor
    Masc(1) = ""                        'Nome
    Masc(2) = "#####-#"                 'Produto
    Masc(3) = ""                        'Nome
    Masc(4) = ""                        'ConversorUnidade
    Masc(5) = "9999999#,#"              'QtdMin
    Masc(6) = "999999999#,##"           'Unitario
    Masc(7) = "99#,#"                   'Frete
    Masc(8) = "99999#.##"               'Encargos
    Masc(9) = "999999999#,##"           'Total
    Masc(10) = "99#,##"                 'DifIcms
    Masc(11) = "99#"                    'Ordem
    TxtGridCotacao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCotacao(0) = "" And FocoPoint = False Then
        For A = 0 To 11
            If A <> 2 Then
                TxtGridCotacao(A) = ""
            Else
                TxtGridCotacaoCmb(A) = ""
            End If
        Next A
        Exit Sub
    End If
    If Len(TxtGridCotacao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCotacao(Index): Mascara: TxtGridCotacao(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT * FROM CadFornecedor" + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + AspTip + TxtGridCotacao(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                 MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                 TxtGridCotacao(Index).SetFocus
                 Set TblCons = Nothing
                 Exit Sub
            Else
                TxtGridCotacao(Index + 1) = TblCons("Nome")
            End If
            Set TblCons = Nothing
        End If
           If Index = 6 Or Index = 7 Or Index = 8 Then
           Total = MVal(TxtGridCotacao(6)) * (1 + MVal(TxtGridCotacao(7)) / 100) + MVal(TxtGridCotacao(8))
           MascMsg = "": MascTip = Masc(9): MascCpo = Total: Mascara:   TxtGridCotacao(9) = MascRet
        End If
    End If
End Sub
Private Sub ListaSocResDemo_Click()
    Screen.MousePointer = vbHourglass
    Produto = Mid(ListaSocResDemo.List(ListaSocResDemo.ListIndex), 52, 7)
    ListaSocResDemoPre.Clear
    '-------------------------------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Fornecedor AS Fornecedor , " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome AS Nome , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Ordem AS Ordem ,  " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Total AS Unitario , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Frete AS Frete , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Encargos AS Encargos , " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.DifIcms AS DifIcms " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResCotTmp" + " ," + Chr(13)
    SQL = SQL + " CadFornecedor"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Fornecedor = CadFornecedor.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " SicSocResCotTmp.Produto = " + MSqlStr(Produto) + Chr(13)
    SQL = SQL + " ORDER BY SicSocResCotTmp.Ordem"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT Qtd " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResPedTmp " + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(Produto)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Fornecedor = " + MSqlStr(TblCons("Fornecedor"))
            Set TblConsQtd = AbreTabela.SqlSELECT(SQL)
            If TblConsQtd.EOF Then
                Qtd = 0
            Else
                Qtd = TblConsQtd("Qtd")
            End If
            Set TblConsQtd = Nothing
            '-------------------------------------------------------------------------------
            SQL = "SELECT SUM(Total) AS Total " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResPedTmp " + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Fornecedor = " + MSqlStr(TblCons("Fornecedor"))
            Set TblConsTotal = AbreTabela.SqlSELECT(SQL)
            Total = TblConsTotal("Total")
            Set TblConsTotal = Nothing
            '-------------------------------------------------------------------------------
            Ms = TblCons("Fornecedor") + " " + Left(TblCons("Nome") + Space(38), 38) + " "
            Ms = Ms + MFormat(TblCons("Ordem"), "99#") + " "
            Ms = Ms + MFormat(Qtd, "99999#,#") + " "
            Ms = Ms + MFormat(TblCons("Unitario"), "9999#,##") + " "
            Ms = Ms + MFormat(Qtd * TblCons("Unitario"), "9999999#,##") + " "
            Ms = Ms + MFormat(Total, "9999999#,##") + " "
            Ms = Ms + MFormat(TblCons("Frete"), "9999#,##") + " "
            Ms = Ms + MFormat(TblCons("Encargos"), "9999#,##") '+ " "
           'Ms = Ms + MFormat(TblCons("DifIcms"), "9999#,##")
            ListaSocResDemoPre.AddItem (Ms)
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
    If ListaSocResDemoPre.ListCount > 0 Then ListaSocResDemoPre.ListIndex = 0
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub ListaSocResDemoPre_DblClick()
    '-------------------------------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '-------------------------------------------------------------------------------
    ListaPro = ListaSocResDemo.List(ListaSocResDemo.ListIndex)
    ListaFor = ListaSocResDemoPre.List(ListaSocResDemoPre.ListIndex)
    '-------------------------------------------------------------------------------
    Fornecedor = Mid(ListaFor, 1, 7)
    Produto = Mid(ListaPro, 52, 7)
    Qtd = MFormat(Mid(ListaFor, 53, 10), "99999999#.###")
    Unitario = MFormat(Mid(ListaFor, 63, 10), "99999999#.####")
    Frete = MFormat(Mid(ListaFor, 99, 10), "99999999#.##")
    Encargos = MFormat(Mid(ListaFor, 110, 10), "99999999#.##")
    Total = MFormat(Mid(ListaFor, 74, 12), "99999999#.##")
    DifIcms = MFormat(Mid(ListaFor, 121, 10), "99999999#.##")
    '-------------------------------------------------------------------------------
    SQL = "SELECT QtdTT " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResItemTmp " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Produto = " + MSqlStr(Produto)
    Set TblConsTT = AbreTabela.SqlSELECT(SQL)
    Qtd = TblConsTT("QtdTT")
    Set TblConsTT = Nothing
    Total = MVal(Qtd) * MVal(Unitario)
    '-------------------------------------------------------------------------------
    SQL = "DELETE SicSocResPedTmp WHERE Produto = " + MSqlStr(Produto)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------
    SQL = "INSERT INTO SicSocResPedTmp (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Fornecedor" + ", " + Chr(13)
    SQL = SQL + "Produto" + ", " + Chr(13)
    SQL = SQL + "Qtd" + ", " + Chr(13)
    SQL = SQL + "Unitario" + ", " + Chr(13)
    SQL = SQL + "Frete" + ", " + Chr(13)
    SQL = SQL + "Encargos" + ", " + Chr(13)
    SQL = SQL + "Total" + ", " + Chr(13)
    SQL = SQL + "DifIcms " + ", " + Chr(13)
    SQL = SQL + "Pedido " + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
    SQL = SQL + AspTip + Fornecedor + AspTip + ", " + Chr(13)
    SQL = SQL + MSqlStr(Produto) + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(Qtd) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(Unitario) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(Frete) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(Encargos) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(Total) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + MStr(DifIcms) + AspTip + ", " + Chr(13)
    SQL = SQL + AspTip + "" + AspTip + ") " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------------------------------
    ListaSocResDemo_Click
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdVencedores_Click()
    If TxtRegistro = "" Then Exit Sub
    '-------------------------------------------------------------------------------
    Me.Hide
    Msg = MsgBox("Deseja gerar agora o pedido somente dos Vencedores ???", vbQuestion + vbYesNo, "Atenção!")
    Me.Show
    DoEvents
    If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            '-------------------------------------------------------------------------------
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Fornecedor AS Fornecedor , " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Produto AS Produto , " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Total AS Unitario , " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Frete AS Frete , " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Encargos AS Encargos , " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.DifIcms AS DifIcms " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResCotTmp " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " SicSocResCotTmp.Ordem = " + AspTip + "1" + AspTip + Chr(13)
            SQL = SQL + " ORDER BY SicSocResCotTmp.Ordem"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                    Fornecedor = TblCons("Fornecedor")
                    Produto = TblCons("Produto")
                    Unitario = TblCons("Unitario")
                    Frete = TblCons("Frete")
                    Encargos = TblCons("Encargos")
                    Total = Mid(ListaFor, 74, 12)
                    DifIcms = Mid(ListaFor, 121, 10)
                    '-------------------------------------------------------------------------------
                    SQL = "SELECT QtdTT " + Chr(13)
                    SQL = SQL + " FROM  " + Chr(13)
                    SQL = SQL + " SicSocResItemTmp " + Chr(13)
                    SQL = SQL + " WHERE  " + Chr(13)
                    SQL = SQL + " Produto = " + MSqlStr(Produto)
                    Set TblConsTT = AbreTabela.SqlSELECT(SQL)
                    Qtd = MVal(TblConsTT("QtdTT"))
                    Set TblConsTT = Nothing
                    Total = Qtd * Unitario
                    '-------------------------------------------------------------------------------
                    SQL = "DELETE SicSocResPedTmp WHERE Produto = " + MSqlStr(Produto)
                    AbreTabela.SqlSELECT (SQL)
                    '-------------------------------------------------------------------------------
                    SQL = "INSERT INTO SicSocResPedTmp (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Fornecedor" + ", " + Chr(13)
                    SQL = SQL + "Produto" + ", " + Chr(13)
                    SQL = SQL + "Qtd" + ", " + Chr(13)
                    SQL = SQL + "Unitario" + ", " + Chr(13)
                    SQL = SQL + "Frete" + ", " + Chr(13)
                    SQL = SQL + "Encargos" + ", " + Chr(13)
                    SQL = SQL + "Total" + ", " + Chr(13)
                    SQL = SQL + "DifIcms " + ", " + Chr(13)
                    SQL = SQL + "Pedido " + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
                    SQL = SQL + AspTip + Fornecedor + AspTip + ", " + Chr(13)
                    SQL = SQL + MSqlStr(Produto) + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Qtd) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Unitario) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Frete) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Encargos) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(Total) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + MStr(DifIcms) + AspTip + ", " + Chr(13)
                    SQL = SQL + AspTip + "" + AspTip + ") " + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '-------------------------------------------------------------------------------
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '-------------------------------------------------------------------------------
            ListaSocResDemo_Click
            '-------------------------------------------------------------------------------
    End If
    Screen.MousePointer = 0
End Sub
Private Sub ListaPrePedido_Click()
    Screen.MousePointer = vbHourglass
    Fornecedor = Mid(ListaPrePedido.List(ListaPrePedido.ListIndex), 62, 7)
    ListaPrePedidoItem.Clear
    '-------------------------------------------------------------------------------
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Produto AS Produto , " + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS Nome , " + Chr(13)
    SQL = SQL + " CadProduto.Capacidade AS Capacidade , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Qtd AS Qtd ,  " + Chr(13)
    SQL = SQL + " 'UN' AS ConversorUnidade , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Unitario AS Unitario , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Frete AS Frete , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Encargos AS Encargos , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Total AS Total , " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.DifIcms AS DifIcms  " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResPedTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " SicSocResPedTmp.Fornecedor = " + MSqlStr(Fornecedor)
    SQL = SQL + " ORDER BY CadProduto.Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Ms = Left(TblCons("Nome") + Space(50), 50) + " "
            Ms = Ms + Left(TblCons("Capacidade") + Space(10), 10) + " "
            Ms = Ms + TblCons("Produto") + " "
            Ms = Ms + MFormat(TblCons("Qtd"), "999999#,#") + " "
            Ms = Ms + "UN" + " "
            Ms = Ms + MFormat(TblCons("Unitario"), "99999#,##") + " "
            Ms = Ms + MFormat(TblCons("Frete"), "999999#,##") + " "
            Ms = Ms + MFormat(TblCons("Encargos"), "999999#,##") + " "
            Ms = Ms + MFormat(TblCons("Total"), "99999999#,##") + " "
            Ms = Ms + MFormat(TblCons("DifIcms"), "99#,###")
            ListaPrePedidoItem.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-------------------------------------------------------------------------------
    If ListaPrePedidoItem.ListCount > 0 Then ListaPrePedidoItem.ListIndex = 0
    '-------------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
