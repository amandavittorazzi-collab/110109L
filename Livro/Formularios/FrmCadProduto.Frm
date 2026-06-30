VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadProduto 
   Caption         =   "Cadastro de Produtos"
   ClientHeight    =   6315
   ClientLeft      =   1965
   ClientTop       =   345
   ClientWidth     =   11415
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmCadProduto.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6315
   ScaleWidth      =   11415
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   208
         Top             =   5070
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
         TabIndex        =   209
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProduto.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   212
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProduto.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   213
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
         TabIndex        =   214
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProduto.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   215
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProduto.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   216
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProduto.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   195
         Left            =   5535
         TabIndex        =   217
         Top             =   5220
         Width           =   855
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   6720
         TabIndex        =   218
         Top             =   5220
         Width           =   735
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
         Top             =   5460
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
         Left            =   120
         Top             =   5460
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
               Picture         =   "FrmCadProduto.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProduto.frx":4A18
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4300
         Left            =   240
         TabIndex        =   1
         Top             =   195
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7594
         _Version        =   393216
         Style           =   1
         Tabs            =   9
         Tab             =   3
         TabsPerRow      =   9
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
         TabCaption(0)   =   "     Cadastro      "
         TabPicture(0)   =   "FrmCadProduto.frx":4D34
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "SSFrame1"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Controles e Conversores"
         TabPicture(1)   =   "FrmCadProduto.frx":4D50
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSFrame2"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   " Compras  "
         TabPicture(2)   =   "FrmCadProduto.frx":4D6C
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraCompra"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "   Fiscais   "
         TabPicture(3)   =   "FrmCadProduto.frx":4D88
         Tab(3).ControlEnabled=   -1  'True
         Tab(3).Control(0)=   "FraFiscais"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "   Demandas   "
         TabPicture(4)   =   "FrmCadProduto.frx":4DA4
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraTabDemanda"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "   Custos   "
         TabPicture(5)   =   "FrmCadProduto.frx":4DC0
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "FraCusto"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "  Vendas  "
         TabPicture(6)   =   "FrmCadProduto.frx":4DDC
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraVenda"
         Tab(6).ControlCount=   1
         TabCaption(7)   =   "   Estoques   "
         TabPicture(7)   =   "FrmCadProduto.frx":4DF8
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "FraTabEstoque"
         Tab(7).Control(1)=   "CmdEstoqueOk"
         Tab(7).ControlCount=   2
         TabCaption(8)   =   "   Vínculos   "
         TabPicture(8)   =   "FrmCadProduto.frx":4E14
         Tab(8).ControlEnabled=   0   'False
         Tab(8).Control(0)=   "FraVinculo"
         Tab(8).ControlCount=   1
         Begin VB.Frame FraVinculo 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   228
            Top             =   400
            Width           =   10875
            Begin Threed.SSCommand CmdGravarVinculo 
               Height          =   405
               Left            =   60
               TabIndex        =   237
               Top             =   3330
               Width           =   10755
               _Version        =   65536
               _ExtentX        =   18971
               _ExtentY        =   706
               _StockProps     =   78
               Caption         =   "CLICK AQUI PARA GRAVAR DEFINITIVAMENTE NO CADASTRO DE PRODUTOS"
               ForeColor       =   8388736
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   3
            End
            Begin VB.ListBox ListaProdutoVinculado 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1530
               Left            =   30
               Sorted          =   -1  'True
               TabIndex        =   230
               Top             =   500
               Width           =   10800
            End
            Begin VB.ListBox ListaProdutoVinculadoDisp 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   480
               Left            =   30
               Sorted          =   -1  'True
               TabIndex        =   229
               Top             =   2600
               Width           =   10800
            End
            Begin VB.Label Label36 
               Alignment       =   2  'Center
               BackColor       =   &H0000C000&
               Caption         =   "PRODUTOS VINCULADOS"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   200
               Left            =   30
               TabIndex        =   234
               Top             =   120
               Width           =   10800
            End
            Begin VB.Label Label35 
               BackColor       =   &H00800000&
               Caption         =   " NOME                                              CÓDIGO  VINCULO  GRUPO CLFM ESP GRUPO ST CUSTO"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   200
               Left            =   30
               TabIndex        =   233
               Top             =   2400
               Width           =   10800
            End
            Begin VB.Label Label34 
               Alignment       =   2  'Center
               BackColor       =   &H000080FF&
               Caption         =   "PRODUTOS A VINCULAR PERTENCENTE AO MESMO GRUPO"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   200
               Left            =   30
               TabIndex        =   232
               Top             =   2200
               Width           =   10800
            End
            Begin VB.Label Label6 
               BackColor       =   &H00800000&
               Caption         =   " NOME                                              CÓDIGO  VINCULO  GRUPO CLFM ESP GRUPO ST CUSTO"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   200
               Index           =   7
               Left            =   30
               TabIndex        =   231
               Top             =   300
               Width           =   10800
            End
         End
         Begin VB.CommandButton CmdEstoqueOk 
            Caption         =   "&Confirmar"
            Height          =   660
            Left            =   -69570
            Picture         =   "FrmCadProduto.frx":4E30
            Style           =   1  'Graphical
            TabIndex        =   195
            Top             =   3300
            Width           =   4050
         End
         Begin VB.Frame FraTabEstoque 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   194
            Top             =   405
            Width           =   10875
            Begin Threed.SSFrame SSFrame5 
               Height          =   1995
               Left            =   5370
               TabIndex        =   198
               Top             =   630
               Width           =   4035
               _Version        =   65536
               _ExtentX        =   7117
               _ExtentY        =   3519
               _StockProps     =   14
               Caption         =   "  NEGAÇÃO  DE  TROCAS "
               ForeColor       =   8388736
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
               Begin VB.TextBox TxtNaoTrocaCli 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000FF&
                  Height          =   405
                  Left            =   3500
                  MaxLength       =   1
                  TabIndex        =   211
                  ToolTipText     =   "Quando marcado não poderá fazer a Troca"
                  Top             =   1350
                  Width           =   345
               End
               Begin VB.TextBox TxtNaoTrocaFor 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000FF&
                  Height          =   405
                  Left            =   3500
                  MaxLength       =   1
                  TabIndex        =   200
                  ToolTipText     =   "Quando marcado não poderá enviar pra Troca"
                  Top             =   570
                  Width           =   345
               End
               Begin VB.Label Label43 
                  AutoSize        =   -1  'True
                  Caption         =   "NÃO será feito trocas para o Cliente :"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   225
                  Left            =   150
                  TabIndex        =   210
                  Top             =   1410
                  Width           =   3135
               End
               Begin VB.Label Label42 
                  AutoSize        =   -1  'True
                  Caption         =   "O Fornecedor NÃO fará trocas :"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   225
                  Left            =   150
                  TabIndex        =   199
                  Top             =   630
                  Width           =   2655
               End
            End
            Begin VB.TextBox TxtGemsSaida 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   360
               Left            =   3570
               MaxLength       =   1
               TabIndex        =   197
               ToolTipText     =   "Quando marcado não se fará controle de estoques , toda entrada gerará a saida automaticamente quando informado aplicação"
               Top             =   780
               Width           =   345
            End
            Begin VB.TextBox TxtCustomedio 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2010
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   204
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2910
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   202
               Top             =   1500
               Width           =   1020
            End
            Begin VB.TextBox TxtEstoque 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   206
               Top             =   2100
               Width           =   1920
            End
            Begin VB.Label LblTipoClasse 
               Alignment       =   2  'Center
               BackColor       =   &H80000018&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000D&
               Height          =   585
               Left            =   150
               TabIndex        =   245
               Top             =   2760
               Width           =   4900
            End
            Begin VB.Label Label45 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackColor       =   &H8000000D&
               Caption         =   " Tipo Mov.para despesas  quando utilizado para Consumo Próprio "
               ForeColor       =   &H8000000E&
               Height          =   210
               Left            =   150
               TabIndex        =   244
               Top             =   2550
               Width           =   4900
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "Apropriar o custo pela entradas de Gems :"
               ForeColor       =   &H000000C0&
               Height          =   210
               Left            =   150
               TabIndex        =   196
               Top             =   780
               Width           =   3090
            End
            Begin VB.Label LblUnEstoque 
               AutoSize        =   -1  'True
               Caption         =   "UN"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   4020
               TabIndex        =   207
               Top             =   2130
               Width           =   270
            End
            Begin VB.Label LblCustomedio 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Médio :"
               Height          =   210
               Left            =   150
               TabIndex        =   203
               Top             =   1800
               Width           =   975
            End
            Begin VB.Label LblPuue 
               AutoSize        =   -1  'True
               Caption         =   "&Data Ultimo Movimento  :"
               Height          =   210
               Left            =   150
               TabIndex        =   201
               Top             =   1500
               Width           =   1740
            End
            Begin VB.Label LblEstoque 
               AutoSize        =   -1  'True
               Caption         =   "&Estoque :"
               Height          =   210
               Left            =   150
               TabIndex        =   205
               Top             =   2100
               Width           =   675
            End
         End
         Begin VB.Frame FraVenda 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   172
            Top             =   400
            Width           =   10875
            Begin VB.TextBox TxtCampanha2 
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
               Left            =   5070
               MaxLength       =   1
               TabIndex        =   183
               ToolTipText     =   "Codigo de Campanha Específica de Fabricantes  "
               Top             =   1550
               Width           =   250
            End
            Begin VB.TextBox TxtCoefPreco 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1900
               TabIndex        =   185
               ToolTipText     =   "Informe um fator que será multiplicado no Praticado para Segundo Preço em Pdv (Ex.Bebida Gelada)"
               Top             =   1900
               Width           =   1080
            End
            Begin VB.TextBox TxtTabelado 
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
               Left            =   5040
               MaxLength       =   1
               TabIndex        =   191
               ToolTipText     =   "Marcar se o preço for fixo pelo fabricante ou governo"
               Top             =   2600
               Width           =   250
            End
            Begin VB.TextBox TxtCampanha 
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
               Left            =   4680
               MaxLength       =   1
               TabIndex        =   182
               ToolTipText     =   "Marcar se pertencente a tabela de preço de vendas"
               Top             =   1550
               Width           =   250
            End
            Begin VB.TextBox TxtComissaoTabela 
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
               Left            =   1900
               MaxLength       =   1
               TabIndex        =   189
               ToolTipText     =   "Marcar se pertencente a tabela de preço de vendas"
               Top             =   2600
               Width           =   250
            End
            Begin VB.TextBox TxtMargem 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1900
               MaxLength       =   9
               TabIndex        =   174
               Top             =   1200
               Width           =   1080
            End
            Begin VB.TextBox TxtVenda 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1900
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   176
               Top             =   500
               Width           =   1920
            End
            Begin VB.TextBox TxtDataajuste 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1900
               MaxLength       =   10
               TabIndex        =   178
               Top             =   850
               Width           =   1200
            End
            Begin VB.TextBox TxtPromocao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1900
               MaxLength       =   9
               TabIndex        =   180
               ToolTipText     =   "Preço para pratica de Atacado ou Promoção Exclusiva"
               Top             =   1550
               Width           =   1080
            End
            Begin VB.TextBox TxtLista 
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
               Left            =   1900
               MaxLength       =   1
               TabIndex        =   187
               ToolTipText     =   "Marcar se pertencente a tabela de preço de vendas"
               Top             =   2250
               Width           =   250
            End
            Begin VB.TextBox TxtTabela 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1900
               MaxLength       =   16
               TabIndex        =   193
               ToolTipText     =   "Preço de Venda Final  para ser praticado - Branquear para igualar ao de Venda"
               Top             =   3000
               Width           =   1920
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Coeficiente 2o.Preço :"
               Height          =   210
               Left            =   150
               TabIndex        =   184
               Top             =   1905
               Width           =   1590
            End
            Begin VB.Label Label44 
               AutoSize        =   -1  'True
               Caption         =   "&Tabelado/Cipado :"
               Height          =   210
               Left            =   3540
               TabIndex        =   190
               Top             =   2600
               Width           =   1290
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "&Campanhas :"
               Height          =   210
               Left            =   3540
               TabIndex        =   181
               Top             =   1545
               Width           =   945
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Comissão Tabela : "
               Height          =   210
               Left            =   150
               TabIndex        =   188
               Top             =   2600
               Width           =   1365
            End
            Begin VB.Label LblMargem 
               AutoSize        =   -1  'True
               Caption         =   "&Margem :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   173
               Top             =   1200
               Width           =   660
            End
            Begin VB.Label LblVenda 
               AutoSize        =   -1  'True
               Caption         =   "&Venda :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   175
               Top             =   500
               Width           =   570
            End
            Begin VB.Label LblDataajuste 
               AutoSize        =   -1  'True
               Caption         =   "&Data Ajuste :"
               Height          =   210
               Left            =   150
               TabIndex        =   177
               Top             =   850
               Width           =   930
            End
            Begin VB.Label LblPromocao 
               AutoSize        =   -1  'True
               Caption         =   "&Promoção/Atacado :"
               Height          =   210
               Left            =   150
               TabIndex        =   179
               Top             =   1550
               Width           =   1470
            End
            Begin VB.Label LblLista 
               AutoSize        =   -1  'True
               Caption         =   "&Lista/TC :"
               Height          =   210
               Left            =   150
               TabIndex        =   186
               Top             =   2250
               Width           =   675
            End
            Begin VB.Label LblTabela 
               AutoSize        =   -1  'True
               Caption         =   "&Tabela/Praticado :"
               Height          =   210
               Left            =   150
               TabIndex        =   192
               Top             =   3000
               Width           =   1290
            End
         End
         Begin VB.Frame FraCusto 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   126
            Top             =   400
            Width           =   10875
            Begin VB.TextBox TxtCustoDevolucao 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   169
               Top             =   2600
               Width           =   1500
            End
            Begin VB.TextBox TxtCustoTransferencia 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   171
               Top             =   2900
               Width           =   1500
            End
            Begin VB.TextBox TxtCustoBase 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2595
               MaxLength       =   9
               TabIndex        =   134
               ToolTipText     =   "Percentual de Redução do Custo Base Fiscal"
               Top             =   800
               Width           =   700
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "CX"
               Height          =   225
               Index           =   3
               Left            =   2805
               TabIndex        =   139
               Top             =   1100
               Width           =   705
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "Peso"
               Height          =   225
               Index           =   2
               Left            =   2100
               TabIndex        =   138
               Top             =   1100
               Width           =   700
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "Valor"
               Height          =   225
               Index           =   1
               Left            =   1395
               TabIndex        =   137
               Top             =   1100
               Width           =   700
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "%"
               Height          =   225
               Index           =   0
               Left            =   930
               TabIndex        =   136
               Top             =   1100
               Value           =   -1  'True
               Width           =   465
            End
            Begin VB.TextBox TxtReposicaoCx 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               MaxLength       =   16
               TabIndex        =   128
               Top             =   200
               Width           =   1500
            End
            Begin VB.TextBox TxtCustoIcms 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   163
               Top             =   1700
               Width           =   1500
            End
            Begin VB.TextBox TxtDescontoNF 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   7155
               MaxLength       =   9
               TabIndex        =   157
               Top             =   800
               Width           =   700
            End
            Begin VB.TextBox TxtDescontoMercadoria 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   7155
               MaxLength       =   9
               TabIndex        =   159
               Top             =   1100
               Width           =   700
            End
            Begin VB.TextBox TxtCustoFinal 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   161
               Top             =   1400
               Width           =   1500
            End
            Begin VB.TextBox TxtIcms 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2595
               MaxLength       =   9
               TabIndex        =   149
               Top             =   2600
               Width           =   700
            End
            Begin VB.TextBox TxtIcmsValor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   151
               Top             =   2900
               Width           =   1500
            End
            Begin VB.TextBox TxtDesconto 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   7155
               MaxLength       =   9
               TabIndex        =   153
               Top             =   200
               Width           =   700
            End
            Begin VB.TextBox TxtDescontoValor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   155
               Top             =   500
               Width           =   1500
            End
            Begin VB.TextBox TxtCustoPrazo 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   165
               Top             =   2000
               Width           =   1500
            End
            Begin VB.TextBox TxtCustoVista 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   6360
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   167
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtFreteValor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   143
               Top             =   1700
               Width           =   1500
            End
            Begin VB.TextBox TxtIpi 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2595
               MaxLength       =   9
               TabIndex        =   145
               Top             =   2000
               Width           =   700
            End
            Begin VB.TextBox TxtIpiValor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   147
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtReposicao 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1800
               MaxLength       =   16
               TabIndex        =   131
               Top             =   500
               Width           =   1500
            End
            Begin VB.TextBox TxtFrete 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2595
               MaxLength       =   9
               TabIndex        =   141
               Top             =   1400
               Width           =   700
            End
            Begin Threed.SSCommand CmdDemo 
               Height          =   1200
               Left            =   8790
               TabIndex        =   227
               ToolTipText     =   "Demonstrativo de Custos"
               Top             =   1950
               Width           =   1320
               _Version        =   65536
               _ExtentX        =   2328
               _ExtentY        =   2117
               _StockProps     =   78
               Caption         =   "&Demonstrativo"
               AutoSize        =   1
               Picture         =   "FrmCadProduto.frx":56FA
            End
            Begin VB.Label LblCustoOperacional 
               Alignment       =   2  'Center
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "CUSTO OPERACIONAL LJ:01  0,000%"
               ForeColor       =   &H00404080&
               Height          =   270
               Left            =   7950
               TabIndex        =   243
               Top             =   1380
               Width           =   2745
            End
            Begin VB.Label Label41 
               AutoSize        =   -1  'True
               Caption         =   "(*) Todas alterações feita na empresa 01 do cadastro de produtos por empresa afetará os valores deste cadastro principal"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   1170
               TabIndex        =   242
               Top             =   3420
               Width           =   8925
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Devolução :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   168
               Top             =   2595
               Width           =   1320
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Transferência:"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   170
               Top             =   2895
               Width           =   1530
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "% de Redução Custo Base :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   133
               Top             =   795
               Width           =   2040
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "Frete :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   135
               Top             =   1095
               Width           =   465
            End
            Begin VB.Label LblCustoCx 
               AutoSize        =   -1  'True
               Caption         =   "CX"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   3450
               TabIndex        =   129
               Top             =   195
               Width           =   240
            End
            Begin VB.Label LblCustoUn 
               AutoSize        =   -1  'True
               Caption         =   "UN"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   3450
               TabIndex        =   132
               Top             =   510
               Width           =   270
            End
            Begin VB.Label Label33 
               AutoSize        =   -1  'True
               Caption         =   "&Repos.Embalagem:"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   127
               Top             =   195
               Width           =   1365
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Prazo :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   164
               Top             =   1995
               Width           =   975
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "% &Desconto Mercadoria :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   158
               Top             =   1095
               Width           =   1830
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               Caption         =   "% Desconto N.Fiscal :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   156
               Top             =   795
               Width           =   1590
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "&Custo  S/Dif.Icms:"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   162
               Top             =   1695
               Width           =   1275
            End
            Begin VB.Label LblIcm 
               AutoSize        =   -1  'True
               Caption         =   "% Dif.de &Icms:"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   148
               Top             =   2595
               Width           =   1035
            End
            Begin VB.Label LblIcmvalor 
               AutoSize        =   -1  'True
               Caption         =   "&Impostos Valor :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   150
               Top             =   2895
               Width           =   1170
            End
            Begin VB.Label LblDesconto 
               AutoSize        =   -1  'True
               Caption         =   "% &Desc.Financ. :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   152
               Top             =   195
               Width           =   1230
            End
            Begin VB.Label LblDescontovalor 
               AutoSize        =   -1  'True
               Caption         =   "&Desconto Valor :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   154
               Top             =   495
               Width           =   1215
            End
            Begin VB.Label LblCustoprazo 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Final :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   160
               Top             =   1395
               Width           =   885
            End
            Begin VB.Label LblCustovista 
               AutoSize        =   -1  'True
               Caption         =   "&Custo Vista :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   4305
               TabIndex        =   166
               Top             =   2295
               Width           =   930
            End
            Begin VB.Label LblFretevalor 
               AutoSize        =   -1  'True
               Caption         =   "&Frete Valor :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   142
               Top             =   1695
               Width           =   900
            End
            Begin VB.Label LblIpi 
               AutoSize        =   -1  'True
               Caption         =   "% &Ipi :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   144
               Top             =   1995
               Width           =   435
            End
            Begin VB.Label LblIpivalor 
               AutoSize        =   -1  'True
               Caption         =   "&Ipi Valor :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   146
               Top             =   2295
               Width           =   675
            End
            Begin VB.Label LblReposicao 
               AutoSize        =   -1  'True
               Caption         =   "&Unitário Sem IPI :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   130
               Top             =   495
               Width           =   1185
            End
            Begin VB.Label LblFrete 
               AutoSize        =   -1  'True
               Caption         =   "% &Frete :"
               ForeColor       =   &H00404080&
               Height          =   210
               Left            =   150
               TabIndex        =   140
               Top             =   1395
               Width           =   660
            End
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   3795
            Left            =   -74950
            TabIndex        =   2
            Top             =   390
            Width           =   10875
            _Version        =   65536
            _ExtentX        =   19182
            _ExtentY        =   6694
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
            Begin VB.TextBox TxtDuplicar 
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
               Left            =   1350
               TabIndex        =   252
               ToolTipText     =   "Informe o Código de Origem"
               Top             =   810
               Width           =   750
            End
            Begin VB.TextBox TxtSetor 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3270
               MaxLength       =   2
               TabIndex        =   29
               ToolTipText     =   "Setores de  Vendas (Departamentos)"
               Top             =   1680
               Width           =   500
            End
            Begin VB.TextBox TxtNaoComercializavel 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1845
               MaxLength       =   1
               TabIndex        =   10
               ToolTipText     =   "Desmarcar para produtos fora de linha"
               Top             =   1590
               Width           =   270
            End
            Begin VB.TextBox TxtEspecie 
               Alignment       =   2  'Center
               Enabled         =   0   'False
               Height          =   285
               Left            =   3270
               MaxLength       =   5
               TabIndex        =   12
               ToolTipText     =   "Classificar de Acordo com a Linhas de Produto"
               Top             =   200
               Width           =   375
            End
            Begin VB.TextBox TxtAtivo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1845
               MaxLength       =   1
               TabIndex        =   8
               ToolTipText     =   "Desmarcar para produtos fora de linha"
               Top             =   1260
               Width           =   270
            End
            Begin VB.TextBox TxtVinculo 
               Alignment       =   2  'Center
               ForeColor       =   &H00004000&
               Height          =   285
               Left            =   1140
               MaxLength       =   7
               TabIndex        =   38
               ToolTipText     =   "Códido do Cabeça do SubItem"
               Top             =   2610
               Width           =   1000
            End
            Begin VB.TextBox TxtEan13 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9150
               MaxLength       =   13
               TabIndex        =   45
               ToolTipText     =   "Código de Barra da Unidade complementar"
               Top             =   2610
               Width           =   1400
            End
            Begin VB.TextBox TxtCadastro 
               Alignment       =   2  'Center
               ForeColor       =   &H00000080&
               Height          =   315
               Left            =   150
               MaxLength       =   10
               TabIndex        =   6
               Top             =   915
               Width           =   1080
            End
            Begin VB.TextBox TxtDum14 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9150
               MaxLength       =   14
               TabIndex        =   41
               ToolTipText     =   "Código de Barra da Embalagem Fechada"
               Top             =   2010
               Width           =   1400
            End
            Begin VB.TextBox TxtEan 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9150
               MaxLength       =   13
               TabIndex        =   43
               ToolTipText     =   "Código de Barra da Unidade-Obrigatório ,se não informado o Sistema Gera automaticamente"
               Top             =   2310
               Width           =   1400
            End
            Begin VB.TextBox TxtUnidade 
               Alignment       =   2  'Center
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   10125
               MaxLength       =   2
               TabIndex        =   27
               Top             =   1400
               Width           =   400
            End
            Begin VB.TextBox TxtCapacidade 
               Height          =   285
               Left            =   6570
               MaxLength       =   15
               TabIndex        =   36
               Tag             =   "Capacidade de embalagem ou validade para produtos peso variaveis (Ex:24x1  ou 15 dd)"
               Top             =   2310
               Width           =   1450
            End
            Begin VB.TextBox TxtNomeComplementar 
               Height          =   795
               Left            =   1140
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   47
               ToolTipText     =   "Descrição detalhada do Produto - O uso do dicionário não terá efeito quando houver um $ no texto"
               Top             =   2910
               Width           =   9405
            End
            Begin VB.TextBox TxtNomeReduzido 
               Height          =   285
               Left            =   1140
               MaxLength       =   20
               TabIndex        =   34
               Tag             =   "Descrição reduzida normalmente utilizado pra etiquetas"
               Top             =   2310
               Width           =   2800
            End
            Begin VB.TextBox TxtReferencia 
               Alignment       =   2  'Center
               ForeColor       =   &H00800080&
               Height          =   285
               Left            =   3270
               MaxLength       =   15
               TabIndex        =   24
               ToolTipText     =   "Grupo de Bens e Serviços ou Código Basico de Fabricação"
               Top             =   1400
               Width           =   1835
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   1140
               MaxLength       =   40
               TabIndex        =   32
               ToolTipText     =   "O uso do dicionário não terá efeito quando houver um $ no texto"
               Top             =   2010
               Width           =   4735
            End
            Begin VB.TextBox TxtEspecificacao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3270
               MaxLength       =   3
               TabIndex        =   21
               Tag             =   "Especificações o Setores de  Utilização"
               Top             =   1100
               Width           =   735
            End
            Begin VB.TextBox TxtGrupo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3270
               MaxLength       =   5
               TabIndex        =   18
               Tag             =   "Grupo de Produtos ou Grupo de Fabricantes"
               Top             =   800
               Width           =   735
            End
            Begin VB.TextBox TxtClasse 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3270
               MaxLength       =   5
               TabIndex        =   15
               ToolTipText     =   "Classificar de Acordo com a Linhas de Produto"
               Top             =   500
               Width           =   675
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   150
               MaxLength       =   8
               TabIndex        =   4
               ToolTipText     =   "Código sequêncial (Produtos para Venda e Revenda 00001 a 79999) (Almoxarifado acima de 79000)"
               Top             =   375
               Width           =   1000
            End
            Begin Threed.SSCommand CmdDuplicar 
               Height          =   850
               Left            =   1320
               TabIndex        =   253
               ToolTipText     =   "Buscar dados de outro código"
               Top             =   240
               Width           =   810
               _Version        =   65536
               _ExtentX        =   1429
               _ExtentY        =   1499
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmCadProduto.frx":5B4C
            End
            Begin VB.Label LblSetorDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3800
               TabIndex        =   30
               Top             =   1680
               Width           =   6750
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "Setor :"
               Height          =   210
               Left            =   2235
               TabIndex        =   28
               Top             =   1680
               Width           =   480
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Não Comercializavel:"
               ForeColor       =   &H000000C0&
               Height          =   210
               Left            =   150
               TabIndex        =   9
               Top             =   1620
               Width           =   1500
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               Caption         =   "Especie :"
               Height          =   210
               Left            =   2235
               TabIndex        =   11
               Top             =   195
               Width           =   660
            End
            Begin VB.Label LblReferenciaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H00800080&
               Height          =   300
               Left            =   5130
               TabIndex        =   25
               Top             =   1395
               Width           =   4605
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "Ativo:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   210
               Left            =   150
               TabIndex        =   7
               Top             =   1290
               Width           =   465
            End
            Begin VB.Label LblVinculo 
               AutoSize        =   -1  'True
               Caption         =   "&Vinculo :"
               Height          =   210
               Left            =   150
               TabIndex        =   37
               Top             =   2610
               Width           =   630
            End
            Begin VB.Label LblVinculoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H00004000&
               Height          =   285
               Left            =   2190
               TabIndex        =   39
               Top             =   2610
               Width           =   5850
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "&Ean 13:"
               Height          =   210
               Left            =   8430
               TabIndex        =   44
               Top             =   2610
               Width           =   540
            End
            Begin VB.Label LblCadastro 
               AutoSize        =   -1  'True
               Caption         =   "&Cadastro :"
               Height          =   210
               Left            =   150
               TabIndex        =   5
               Top             =   705
               Width           =   750
            End
            Begin VB.Label LblDum14 
               AutoSize        =   -1  'True
               Caption         =   "Dum 1&4 :"
               Height          =   210
               Left            =   8430
               TabIndex        =   40
               Top             =   2010
               Width           =   630
            End
            Begin VB.Label LblEan 
               AutoSize        =   -1  'True
               Caption         =   "&Ean 13:"
               Height          =   210
               Left            =   8430
               TabIndex        =   42
               Top             =   2310
               Width           =   540
            End
            Begin VB.Label LblUnidade 
               AutoSize        =   -1  'True
               Caption         =   "Un :"
               Height          =   210
               Left            =   9780
               TabIndex        =   26
               Top             =   1395
               Width           =   285
            End
            Begin VB.Label LblCapacidade 
               AutoSize        =   -1  'True
               Caption         =   "&Capacidade/Validade :"
               Height          =   210
               Left            =   4650
               TabIndex        =   35
               Top             =   2310
               Width           =   1620
            End
            Begin VB.Label LblNomeComplementar 
               Caption         =   "&Descrição: "
               Height          =   195
               Left            =   150
               TabIndex        =   46
               Top             =   2910
               Width           =   810
            End
            Begin VB.Label LblNomeReduzido 
               AutoSize        =   -1  'True
               Caption         =   "&Reduzida :"
               Height          =   210
               Left            =   150
               TabIndex        =   33
               Top             =   2310
               Width           =   765
            End
            Begin VB.Label LblReferencia 
               AutoSize        =   -1  'True
               Caption         =   "Referência :"
               Height          =   210
               Left            =   2235
               TabIndex        =   23
               Top             =   1395
               Width           =   885
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   150
               TabIndex        =   31
               Top             =   2010
               Width           =   495
            End
            Begin VB.Label LblEspecificacaoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   4020
               TabIndex        =   22
               Top             =   1095
               Width           =   6495
            End
            Begin VB.Label LblEspecificacao 
               AutoSize        =   -1  'True
               Caption         =   "Especif/Setor:"
               Height          =   210
               Left            =   2235
               TabIndex        =   20
               Top             =   1095
               Width           =   1020
            End
            Begin VB.Label LblGrupoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   4020
               TabIndex        =   19
               Top             =   795
               Width           =   6495
            End
            Begin VB.Label LblGrupo 
               AutoSize        =   -1  'True
               Caption         =   "Grupo/Fabr  :"
               Height          =   210
               Left            =   2235
               TabIndex        =   17
               Top             =   795
               Width           =   960
            End
            Begin VB.Label LblClasseDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3945
               TabIndex        =   16
               Top             =   495
               Width           =   6570
            End
            Begin VB.Label LblClasse 
               AutoSize        =   -1  'True
               Caption         =   "Classe/Fam :"
               Height          =   210
               Left            =   2250
               TabIndex        =   14
               Top             =   495
               Width           =   930
            End
            Begin VB.Label LblEspecieDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3645
               TabIndex        =   13
               Top             =   195
               Width           =   6870
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   150
               TabIndex        =   3
               Top             =   165
               Width           =   585
            End
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   48
            Top             =   400
            Width           =   10875
            _Version        =   65536
            _ExtentX        =   19182
            _ExtentY        =   6703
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
            Begin VB.TextBox TxtVolume 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1785
               TabIndex        =   65
               ToolTipText     =   "Informe o volume de referência do produto (Ex: 0,500 - Meio Litro ou 500g etc)"
               Top             =   2700
               Width           =   1371
            End
            Begin VB.TextBox TxtConversorUnidade 
               Alignment       =   2  'Center
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   5415
               MaxLength       =   2
               TabIndex        =   62
               Top             =   2160
               Width           =   400
            End
            Begin VB.TextBox TxtCompraFator 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1785
               LinkItem        =   "2400"
               MaxLength       =   13
               TabIndex        =   59
               Top             =   2160
               Width           =   1603
            End
            Begin VB.TextBox TxtConversorFator 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3810
               LinkItem        =   "2400"
               MaxLength       =   13
               TabIndex        =   61
               Top             =   2160
               Width           =   1603
            End
            Begin VB.TextBox TxtEtiquetaTipo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4500
               MaxLength       =   1
               TabIndex        =   70
               Top             =   3300
               Width           =   400
            End
            Begin VB.TextBox TxtEtiquetaQtd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1785
               MaxLength       =   11
               TabIndex        =   67
               Top             =   3300
               Width           =   1371
            End
            Begin VB.TextBox TxtPlanilha 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1785
               MaxLength       =   4
               TabIndex        =   56
               ToolTipText     =   "Produto Fabricação"
               Top             =   1635
               Width           =   559
            End
            Begin VB.TextBox TxtArmazenagem 
               Height          =   285
               Left            =   1785
               MaxLength       =   15
               TabIndex        =   54
               ToolTipText     =   "Localização do Produto ou Material - Num.Almoxarifado/Corredor/Setor/Gaveta etc..."
               Top             =   1155
               Width           =   1835
            End
            Begin VB.TextBox TxtPesoBruto 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1785
               MaxLength       =   11
               TabIndex        =   52
               ToolTipText     =   "Somente para produtos que existe a possibilidade de emissão de de notas físcais de vendas , devolução ou remessa"
               Top             =   855
               Width           =   1371
            End
            Begin VB.TextBox TxtPesoLiquido 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1785
               MaxLength       =   11
               TabIndex        =   50
               ToolTipText     =   "Somente para produtos que existe a possibilidade de emissão de de notas físcais de vendas , devolução ou remessa"
               Top             =   555
               Width           =   1371
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "&Volume :"
               Height          =   210
               Left            =   150
               TabIndex        =   64
               Top             =   2700
               Width           =   630
            End
            Begin VB.Label LblConversorFator 
               AutoSize        =   -1  'True
               Caption         =   "Con&versor:"
               Height          =   210
               Left            =   150
               TabIndex        =   58
               Top             =   2160
               Width           =   810
            End
            Begin VB.Label LblUnConversor 
               Alignment       =   2  'Center
               BackColor       =   &H000000C0&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   285
               Left            =   3375
               TabIndex        =   60
               Top             =   2160
               Width           =   375
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               Caption         =   "<<<Fator da unidade (Caixas/Latas/Galões/Tambor)"
               ForeColor       =   &H00800000&
               Height          =   210
               Left            =   5955
               TabIndex        =   63
               Top             =   2175
               Width           =   3735
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "( I )ndividual  (V)ariável - Não Emite    (T)otal - 1 etiqueta para a entrada"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   4950
               TabIndex        =   71
               Top             =   3300
               Width           =   5700
            End
            Begin VB.Label LblEtqTipo 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo :"
               Height          =   210
               Left            =   4020
               TabIndex        =   69
               Top             =   3300
               Width           =   390
            End
            Begin VB.Label LblUnEtq 
               AutoSize        =   -1  'True
               Caption         =   "UN"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   3195
               TabIndex        =   68
               Top             =   3300
               Width           =   270
            End
            Begin VB.Label LblEtiquetaQtd 
               AutoSize        =   -1  'True
               Caption         =   "1 Etiqueta ="
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   150
               TabIndex        =   66
               Top             =   3300
               Width           =   1125
            End
            Begin VB.Label LblPlanilhaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2385
               TabIndex        =   57
               Top             =   1635
               Width           =   6555
            End
            Begin VB.Label LblPlanilha 
               AutoSize        =   -1  'True
               Caption         =   "&Planilha Rateio:"
               Height          =   210
               Left            =   150
               TabIndex        =   55
               Top             =   1635
               Width           =   1080
            End
            Begin VB.Label LblArmazenagem 
               AutoSize        =   -1  'True
               Caption         =   "Arma&zenagem :"
               Height          =   210
               Left            =   150
               TabIndex        =   53
               Top             =   1155
               Width           =   1140
            End
            Begin VB.Label LblPesoBruto 
               AutoSize        =   -1  'True
               Caption         =   "Peso &Bruto :"
               Height          =   210
               Left            =   150
               TabIndex        =   51
               Top             =   855
               Width           =   885
            End
            Begin VB.Label LblPesoLiquido 
               AutoSize        =   -1  'True
               Caption         =   "Peso Lí&quido :"
               Height          =   210
               Left            =   150
               TabIndex        =   49
               Top             =   555
               Width           =   1005
            End
         End
         Begin Threed.SSFrame FraCompra 
            Height          =   3795
            Left            =   -74970
            TabIndex        =   72
            Top             =   405
            Width           =   10875
            _Version        =   65536
            _ExtentX        =   19182
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtMinMaxCalc 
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
               TabIndex        =   77
               ToolTipText     =   "Marcar para o Sistema Calcular Mínimos e Máximos de acôrdo com a Demanda"
               Top             =   820
               Width           =   250
            End
            Begin VB.TextBox TxtAssociado 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2250
               MaxLength       =   5
               TabIndex        =   81
               ToolTipText     =   "Classificar de Acordo com a Linhas de Produto"
               Top             =   1600
               Width           =   675
            End
            Begin VB.TextBox TxtRecebeDevolve 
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
               Left            =   3900
               MaxLength       =   1
               TabIndex        =   86
               ToolTipText     =   "Marcar se poderá Receber mesmo Fora do Mix, mas será devolvido automaticamente"
               Top             =   2500
               Width           =   250
            End
            Begin VB.TextBox TxtCompraFilial 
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
               Left            =   2250
               MaxLength       =   1
               TabIndex        =   85
               ToolTipText     =   "Marcar se a Filial poderá comprar diretamente do Fornecedor"
               Top             =   2500
               Width           =   250
            End
            Begin VB.TextBox TxtDescAtacado 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   350
               TabIndex        =   84
               ToolTipText     =   "% de Desconto na Tabela Padrão 01 para Vendas de Atacado"
               Top             =   2500
               Width           =   791
            End
            Begin VB.TextBox TxtCompraTmpRep 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7290
               MaxLength       =   6
               TabIndex        =   78
               Text            =   " "
               Top             =   820
               Width           =   791
            End
            Begin VB.TextBox TxtCompraMinima 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   270
               LinkItem        =   "2400"
               MaxLength       =   11
               TabIndex        =   74
               ToolTipText     =   "Menor quantidade PossÍvel de Compra"
               Top             =   820
               Width           =   1395
            End
            Begin VB.TextBox TxtGiro 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8730
               MaxLength       =   6
               TabIndex        =   79
               Text            =   "      "
               Top             =   820
               Width           =   791
            End
            Begin VB.TextBox TxtMaximo 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3210
               MaxLength       =   11
               TabIndex        =   76
               ToolTipText     =   "Quantidade Máxima de Estoques Sugerido pela Gerência Administrativa de Produtos"
               Top             =   820
               Width           =   1395
            End
            Begin VB.TextBox TxtMinimo 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1740
               MaxLength       =   11
               TabIndex        =   75
               ToolTipText     =   "Quantidade Mínima de Estoques Sugerido pela Gerência Administrativa de Produtos"
               Top             =   820
               Width           =   1395
            End
            Begin VB.TextBox TxtCompraSeguranca 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8070
               MaxLength       =   11
               TabIndex        =   87
               ToolTipText     =   "Menor Estoque Estabelecido Pelo Responsável da Área"
               Top             =   2500
               Width           =   1395
            End
            Begin VB.Label Label13 
               Alignment       =   2  'Center
               Caption         =   $"FrmCadProduto.frx":6426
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
               Height          =   480
               Left            =   240
               TabIndex        =   251
               Top             =   3120
               Width           =   10395
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               Caption         =   "Associado Resposável :"
               Height          =   210
               Left            =   270
               TabIndex        =   80
               Top             =   1600
               Width           =   1770
            End
            Begin VB.Label LblAssociadoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2925
               TabIndex        =   82
               Top             =   1600
               Width           =   6585
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   $"FrmCadProduto.frx":64B5
               Height          =   210
               Left            =   180
               TabIndex        =   83
               Top             =   2280
               Width           =   9000
            End
            Begin VB.Label LblCompraMinimo 
               AutoSize        =   -1  'True
               Caption         =   $"FrmCadProduto.frx":6554
               Height          =   210
               Left            =   270
               TabIndex        =   73
               Top             =   600
               Width           =   9300
            End
         End
         Begin Threed.SSFrame FraFiscais 
            Height          =   3855
            Left            =   45
            TabIndex        =   88
            Top             =   390
            Width           =   10875
            _Version        =   65536
            _ExtentX        =   19182
            _ExtentY        =   6800
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.CheckBox ChkIvaPvv 
               Caption         =   "Forçar Programação       de IVA e Pauta"
               ForeColor       =   &H000000FF&
               Height          =   435
               Left            =   4710
               TabIndex        =   254
               Top             =   2010
               Width           =   1845
            End
            Begin VB.ComboBox TxtPautaUF 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   150
               Sorted          =   -1  'True
               TabIndex        =   249
               ToolTipText     =   "Para não incluir pauta Limpe a UF"
               Top             =   2820
               Width           =   655
            End
            Begin VB.ComboBox ListaPauta 
               BeginProperty Font 
                  Name            =   "Courier"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   800
               TabIndex        =   225
               ToolTipText     =   $"FrmCadProduto.frx":65E6
               Top             =   2820
               Width           =   4750
            End
            Begin VB.ComboBox TxtSituacaoFE 
               Height          =   330
               Left            =   3075
               TabIndex        =   99
               ToolTipText     =   "Excluir[Click e digite sinal de menos ( - )  ]   Incluir[Situação  Data de Inicio]"
               Top             =   1200
               Width           =   1600
            End
            Begin VB.ComboBox TxtSituacao 
               Height          =   330
               Left            =   3075
               TabIndex        =   96
               ToolTipText     =   "Excluir[Click e digite sinal de menos ( - )  ]   Incluir[Situação  Data de Inicio]"
               Top             =   850
               Width           =   1600
            End
            Begin VB.ComboBox TxtDepartamento 
               Height          =   330
               Left            =   3075
               TabIndex        =   93
               ToolTipText     =   "Excluir[Click e digite sinal de menos ( - )  ]    Incluir[Departamento  Data de Inicio]"
               Top             =   500
               Width           =   1500
            End
            Begin VB.ComboBox TxtDecreto 
               Height          =   330
               Left            =   3075
               TabIndex        =   90
               ToolTipText     =   "Excluir[Click e digite sinal de menos ( - )  ]   Incluir[Decreto Data de Inicio]"
               Top             =   150
               Width           =   1750
            End
            Begin VB.ComboBox TxtCf 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Left            =   2565
               TabIndex        =   120
               Text            =   "000"
               Top             =   3300
               Width           =   700
            End
            Begin VB.TextBox TxtSintegraIpi 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3075
               TabIndex        =   102
               Top             =   1550
               Width           =   690
            End
            Begin VB.TextBox TxtSintegraIcm 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4275
               TabIndex        =   104
               Top             =   1550
               Width           =   690
            End
            Begin VB.TextBox TxtSintegraReducao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   5760
               TabIndex        =   106
               Top             =   1550
               Width           =   690
            End
            Begin VB.ComboBox ListaPVV 
               BeginProperty Font 
                  Name            =   "Courier"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   150
               TabIndex        =   222
               ToolTipText     =   "Para  incluir digite apenas o IVA e PVV separado por TRAÇO  (Selecione a data do Sistema para o Inicio do IVA-PVV)"
               Top             =   2220
               Width           =   4185
            End
            Begin VB.TextBox TxtSimilar 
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
               ForeColor       =   &H00800000&
               Height          =   315
               Left            =   5810
               TabIndex        =   236
               Top             =   3090
               Visible         =   0   'False
               Width           =   750
            End
            Begin VB.TextBox TxtVendaME 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   10210
               MaxLength       =   8
               TabIndex        =   123
               Top             =   3300
               Width           =   250
            End
            Begin VB.TextBox TxtIbama 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   10210
               MaxLength       =   8
               TabIndex        =   118
               Top             =   2950
               Width           =   250
            End
            Begin VB.TextBox TxtCreditoCofinsPer 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9370
               TabIndex        =   116
               Top             =   2600
               Width           =   1080
            End
            Begin VB.TextBox TxtCreditoPisPer 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9370
               TabIndex        =   113
               Top             =   1900
               Width           =   1080
            End
            Begin VB.TextBox TxtCreditoCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   9100
               MaxLength       =   8
               TabIndex        =   115
               Top             =   2600
               Width           =   250
            End
            Begin VB.TextBox TxtCreditoPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   9100
               MaxLength       =   8
               TabIndex        =   112
               Top             =   1900
               Width           =   250
            End
            Begin VB.TextBox TxtDebitoIpi 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   10210
               MaxLength       =   8
               TabIndex        =   110
               Top             =   2250
               Width           =   250
            End
            Begin VB.TextBox TxtCreditoIcms 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   9100
               MaxLength       =   8
               TabIndex        =   108
               Top             =   1550
               Width           =   250
            End
            Begin VB.TextBox TxtDip 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3285
               MaxLength       =   8
               TabIndex        =   121
               ToolTipText     =   "Tabela de Incidência do Imposto Sobre Produtos Industrializados"
               Top             =   3300
               Width           =   1080
            End
            Begin Threed.SSCommand CmdSimilar 
               Height          =   870
               Left            =   5790
               TabIndex        =   235
               ToolTipText     =   "Buscar Dados Similares"
               Top             =   2550
               Width           =   805
               _Version        =   65536
               _ExtentX        =   1420
               _ExtentY        =   1535
               _StockProps     =   78
               Caption         =   "&Similar"
               AutoSize        =   1
               Picture         =   "FrmCadProduto.frx":6670
            End
            Begin Threed.SSCommand CmdListaPvv 
               Height          =   300
               Left            =   4380
               TabIndex        =   223
               ToolTipText     =   "Excluir"
               Top             =   2220
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   0
               Picture         =   "FrmCadProduto.frx":698A
            End
            Begin Threed.SSCommand CmdListaPauta 
               Height          =   300
               Left            =   5500
               TabIndex        =   226
               ToolTipText     =   "Excluir"
               Top             =   2820
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   0
               Picture         =   "FrmCadProduto.frx":6AE4
            End
            Begin VB.Label Label5 
               Alignment       =   2  'Center
               BackColor       =   &H000000FF&
               Caption         =   "ATENÇÃO ! ! !    NOVOS PRODUTOS DE SUBST.TRIBUTARIA  É OBRIGATÓRIO INFORMAR OS HISTÓRICOS ANTERIORES"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   225
               Left            =   150
               TabIndex        =   250
               Top             =   3630
               Width           =   10665
            End
            Begin VB.Label LblListaPauta 
               BackColor       =   &H8000000D&
               Caption         =   "   UF               PAUTA ICMS(R$)     PAUTA IPI(R$)           INÍCIO          em UN"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   150
               TabIndex        =   224
               Top             =   2580
               Width           =   5650
            End
            Begin VB.Label LblDecretoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4860
               TabIndex        =   91
               Top             =   150
               Width           =   5850
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Padrões do Sintegra (%)            &Ipi :"
               Height          =   210
               Index           =   8
               Left            =   150
               TabIndex        =   101
               Top             =   1550
               Width           =   2565
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Icms:"
               Height          =   210
               Index           =   9
               Left            =   3840
               TabIndex        =   103
               Top             =   1550
               Width           =   375
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Redução:"
               Height          =   210
               Index           =   10
               Left            =   5055
               TabIndex        =   105
               Top             =   1550
               Width           =   690
            End
            Begin VB.Label LblListaPvv 
               BackColor       =   &H8000000D&
               Caption         =   "      IVA (%)                PVV (R$)                INÍCIO          em UN"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   150
               TabIndex        =   221
               Top             =   1980
               Width           =   4485
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Vendas ME e PF Base Icms Cheia:"
               Height          =   210
               Index           =   6
               Left            =   6650
               TabIndex        =   122
               Top             =   3300
               Width           =   2475
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&IBAMA :"
               Height          =   210
               Index           =   5
               Left            =   6650
               TabIndex        =   117
               Top             =   2950
               Width           =   585
            End
            Begin VB.Label Label31 
               AutoSize        =   -1  'True
               Caption         =   "&Situação Trib. Ou.Est.(Fat.Saídas) :"
               Height          =   210
               Left            =   150
               TabIndex        =   98
               Top             =   1200
               Width           =   2535
            End
            Begin VB.Label LblSituacaoFEDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4700
               TabIndex        =   100
               Top             =   1200
               Width           =   6000
            End
            Begin VB.Label Label24 
               Caption         =   "1-Trib. 2-Isento 3-ST    4-Outras"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   9510
               TabIndex        =   220
               Top             =   1550
               Width           =   1080
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "%Débito e Crédito de COFINS :"
               Height          =   210
               Index           =   4
               Left            =   6650
               TabIndex        =   114
               Top             =   2600
               Width           =   2205
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "% Dédito e Crédito de PIS :"
               Height          =   210
               Index           =   3
               Left            =   6650
               TabIndex        =   111
               Top             =   1900
               Width           =   1920
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "&Depto Faturamento de Saídas :"
               Height          =   210
               Left            =   150
               TabIndex        =   92
               Top             =   500
               Width           =   2220
            End
            Begin VB.Label LblDepartamentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4600
               TabIndex        =   94
               Top             =   500
               Width           =   6100
            End
            Begin VB.Label LblSituacaoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4700
               TabIndex        =   97
               Top             =   850
               Width           =   6000
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Débito de IPI (Custo Compra) :"
               Height          =   210
               Index           =   2
               Left            =   6650
               TabIndex        =   109
               Top             =   2250
               Width           =   2145
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Crédito de ICMS(Custo Compra) :"
               Height          =   210
               Index           =   1
               Left            =   6650
               TabIndex        =   107
               Top             =   1550
               Width           =   2370
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Código da TIPI p/ a DIP  (NCM) :"
               Height          =   210
               Index           =   0
               Left            =   270
               TabIndex        =   119
               Top             =   3300
               Width           =   2220
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Decreto/Departamento Fiscal :"
               Height          =   210
               Left            =   150
               TabIndex        =   89
               Top             =   150
               Width           =   2175
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&Situação Trib . (Fat.Saídas) :"
               Height          =   210
               Left            =   150
               TabIndex        =   95
               Top             =   850
               Width           =   2055
            End
         End
         Begin Threed.SSFrame FraTabDemanda 
            Height          =   3800
            Left            =   -74950
            TabIndex        =   124
            Top             =   400
            Width           =   10875
            _Version        =   65536
            _ExtentX        =   19182
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.CheckBox ChkTodos 
               Caption         =   "Check1"
               Height          =   210
               Left            =   960
               TabIndex        =   247
               ToolTipText     =   "Marcar e Desmarcar Todos"
               Top             =   2430
               Width           =   160
            End
            Begin VB.TextBox TxtListaDemanda 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   2235
               Left            =   60
               MultiLine       =   -1  'True
               ScrollBars      =   3  'Both
               TabIndex        =   246
               Top             =   180
               Width           =   10785
            End
            Begin VB.ListBox ListaEmpresa 
               Height          =   1020
               Left            =   900
               Sorted          =   -1  'True
               Style           =   1  'Checkbox
               TabIndex        =   238
               Top             =   2640
               Width           =   2700
            End
            Begin VB.Label LblDemanda 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   270
               Left            =   5010
               TabIndex        =   248
               ToolTipText     =   "Esta demanda não é inteligente,considera padrão meses com dias cheios de Vendas"
               Top             =   2940
               Width           =   4995
            End
            Begin VB.Label Label4 
               BackColor       =   &H8000000D&
               Caption         =   " PROJ.DEMANDA   MÊS    TRIMESTRE        ANUAL"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   210
               Left            =   4995
               TabIndex        =   125
               Top             =   2760
               Width           =   5000
            End
            Begin VB.Label Label40 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "EMPRESAS"
               ForeColor       =   &H80000005&
               Height          =   195
               Left            =   900
               TabIndex        =   239
               Top             =   2430
               Width           =   2700
            End
         End
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   241
         ToolTipText     =   "EFETIVAR"
         Top             =   4530
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadProduto.frx":6C3E
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "CODIGO-DESCRICAO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   180
         TabIndex        =   240
         Top             =   4710
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   219
      Top             =   0
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   11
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
            Object.Visible         =   0   'False
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importação do Cadastro"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadProduto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim CodigoDuplicar As String
Dim DemandaOk As Boolean
Dim DipPress As Boolean
Dim Opcao As String
Dim ProdutoAlmoxaridado As Boolean
Dim Servico As Boolean
Dim TblCadProduto As Recordset
Dim TblCadProdutoAux As Recordset
Dim UfPauta As String
Dim Titulo As String
Private ToolTip As cTooltip
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '*****************************************************************************************************************************
    '********************************************* CADPRODUTOPAUTA ***************************************************************
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    TabelaTmp = "CadProdutoPautaTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia FROM CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Codigo IN(" + Chr(13)
    SQL = SQL + "           SELECT SUBSTR(Codigo,4,2)" + Chr(13)
    SQL = SQL + "           FROM (" + Chr(13)
    SQL = SQL + "                 SELECT '000'||Codigo AS Codigo FROM CadEmpresa" + Chr(13)
    SQL = SQL + "                 WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    SQL = SQL + "                 MINUS" + Chr(13)
    SQL = SQL + "                 SELECT Codigo AS Codigo  FROM Estlocal" + Chr(13)
    SQL = SQL + "                )" + Chr(13)
    SQL = SQL + "          )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
             SQL = " INSERT INTO EstLocal (Codigo,Nome) VALUES (" + MSqlStr("000" + TblCons("Codigo")) + "," + MSqlStr(TblCons("Fantasia")) + ")"
             AbreTabela.SqlSELECT (SQL)
             TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT Percentual FROM CadProdutoCOperacional " + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = '01'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCustoOperacional = "CUSTO OPERACIONAL L:01" + MFormat(TblCons("Percentual"), "999#,###") + "%"
    Else
        LblCustoOperacional = ""
        LblCustoOperacional.Visible = False
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    TabNavegacao.Tab = 0
    '*****************************************************************************************************************************
    '********************************************* PAUTA ************************************************************************
    '*****************************************************************************************************************************
    TxtPautaUF.AddItem ("AC")
    TxtPautaUF.AddItem ("AL")
    TxtPautaUF.AddItem ("AM")
    TxtPautaUF.AddItem ("AP")
    TxtPautaUF.AddItem ("BA")
    TxtPautaUF.AddItem ("CE")
    TxtPautaUF.AddItem ("DF")
    TxtPautaUF.AddItem ("ES")
    TxtPautaUF.AddItem ("GO")
    TxtPautaUF.AddItem ("MA")
    TxtPautaUF.AddItem ("MG")
    TxtPautaUF.AddItem ("MS")
    TxtPautaUF.AddItem ("MT")
    TxtPautaUF.AddItem ("PA")
    TxtPautaUF.AddItem ("PB")
    TxtPautaUF.AddItem ("PE")
    TxtPautaUF.AddItem ("PI")
    TxtPautaUF.AddItem ("PR")
    TxtPautaUF.AddItem ("RJ")
    TxtPautaUF.AddItem ("RN")
    TxtPautaUF.AddItem ("RO")
    TxtPautaUF.AddItem ("RR")
    TxtPautaUF.AddItem ("RS")
    TxtPautaUF.AddItem ("SC")
    TxtPautaUF.AddItem ("SE")
    TxtPautaUF.AddItem ("SP")
    TxtPautaUF.AddItem ("TO")
    '*****************************************************************************************************************************
    Ativa_Botao
    AtualizaCusto
    Unload FrmCadProdutoEmpresa
    Unload FrmCadProdutoDemonstrativo
    CarregaEmpresa
    VerificaCodigoPadrao
    '*****************************************************************************************************************************
    ProdutoFormacao
    '*****************************************************************************************************************************
    ToolMensagem
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM CadProdutoCf ORDER BY Codigo"
    Set TblConsCf = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCf.EOF) Then
       TblConsCf.MoveFirst
       While Not (TblConsCf.EOF)
          TxtCf.AddItem (TblConsCf("Codigo") + " " + TblConsCf("Nome"))
          TblConsCf.MoveNext
       Wend
    End If
    Set TblConsCf = Nothing
    '*****************************************************************************************************************************
    If RegistroExiste("PcpPlanilha", "Codigo", "0000") = False Then SQL = " INSERT INTO PcpPlanilha(Codigo,Descricao) VALUES ('0000','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End Sub
Private Sub ToolMensagem()
    '******* TOOLTIPMULTIPLAS LINHAS ********************************************************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 800       ' In Pixels
        .VisibleTime = 10000  ' In Milliseconds, 2000 = 2 seconds
        .DelayTime = 500      ' In Milliseconds
        .AddControl TxtCompraTmpRep, UCase(MCenterSt("Menor Período entre o Pedido e a Entrega em Dias", 60) + vbCrLf + MCenterSt("Usado para Calculo de Estoque Mínimo", 60) + vbCrLf + MCenterSt("Minimo = Demanda * Dias Reposicao * 1.2", 60) + vbCrLf + MCenterSt("QUANDO NÃO INFORMADO ASSUMIRÁ O PADRÃO DO GRUPO DE PRODUTOS", 60))
        .AddControl TxtGiro, UCase(MCenterSt("Máximo de dias para Reposição de Acordo com Sazionalidade/Pericividade/Custo", 80) + vbCrLf + MCenterSt("(Sugestão Prazo da Visita do Representante + Tempo de Reposição)", 80) + vbCrLf + MCenterSt("Usado para Calculo de Estoque Máximo e Sugestão de Compras", 80) + vbCrLf + MCenterSt("Máximo = Demanda * Giro Máximo", 80) + vbCrLf + MCenterSt("Sugestão de Compras  = Demanda * Giro Máximo * 1.3 - Estoque", 80) + vbCrLf + MCenterSt("QUANDO NÃO INFORMADO ASSUMIRÁ O PADRÃO DO GRUPO DE PRODUTOS", 80))
        Set .Font = ToolTipFont
    End With
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadProdutos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Produtos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Limpa_Campos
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
    Desativa_Campos
    TabNavegacao.Tab = 0
    CmdOkEfetivar.Visible = False
    CmdDuplicar.Visible = False
    CmdDuplicar.Height = 850
    TxtDuplicar.Visible = False
    '*****************************************************************************************************************************
    '********************************************* BOTOES ***********************************************************************
    '*****************************************************************************************************************************
    Dim Botao(20)
    Dim BotaoOk(20)
    Dim BotaoMax
    Botao(1) = "Inclusão":           BotaoOk(1) = 1
    Botao(2) = "Exclusão":           BotaoOk(2) = 2
    Botao(3) = "Alteração":          BotaoOk(3) = 3
    Botao(4) = "Verificar":          BotaoOk(4) = 4
    Botao(5) = "Consultar":          BotaoOk(5) = 5
    Botao(6) = "Grid de Consulta":   BotaoOk(6) = 6
    Botao(7) = "Listagens":          BotaoOk(7) = 7
    Botao(8) = "Importar":           BotaoOk(8) = 8
    '*****************************************************************************************************************************
    BotaoMax = "08"
    '*****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES *************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + BotaoMax + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + UCase(CadProduto) + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(UCase("CADPRODUTO")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(Val(BotaoMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CADPRODUTO"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("CADPRODUTO")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(BotaoMax)
        If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then
            TlbOpcoes.Buttons(BotaoOk(A)).Visible = False
        Else
            TlbOpcoes.Buttons(BotaoOk(A)).Visible = True
        End If
    Next A
    '*****************************************************************************************************************************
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
    TabNavegacao.Tab = 0
    CmdOkEfetivar.Visible = True
    CmdDuplicar.Visible = False
    CmdDuplicar.Height = 850
    TxtDuplicar.Visible = False
End Sub
Private Sub Ativa_Campos()
    '*****************************************************************************************************************************
    '********************************************* PASTAS ***********************************************************************
    '*****************************************************************************************************************************
    Dim Pasta(20)
    Dim PastaOk(20) As Boolean
    Dim PastaMax
    '*****************************************************************************************************************************
    Pasta(1) = "Cadastro":            PastaOk(1) = True
    Pasta(2) = "Controles":           PastaOk(2) = True
    Pasta(3) = "Compras":             PastaOk(3) = True
    Pasta(4) = "Fiscais":             PastaOk(4) = True
    Pasta(5) = "Orçamento":           PastaOk(5) = True
    Pasta(6) = "Custos":              PastaOk(6) = True
    Pasta(7) = "Vendas":              PastaOk(7) = True
    Pasta(8) = "Estoques":            PastaOk(8) = True
    Pasta(9) = "Vinculos":            PastaOk(9) = True
    '*****************************************************************************************************************************
    PastaMax = "09"
    '*****************************************************************************************************************************
    '********************************************* ADICIONAR PASTAS *************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM MnuPasta WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Pasta = " + MSqlStr(PastaMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuPasta WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS AS PASTAS" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + UCase(CadProduto) + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM MnuPasta WHERE Programa= " + MSqlStr(UCase("CADPRODUTO"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(PastaMax)
            SQL = " INSERT INTO MnuPasta(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Pasta , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(UCase("CADPRODUTO")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Pasta(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " PastaAcesso = " + MSqlStr(Left(String(Val(PastaMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CADPRODUTO"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("CADPRODUTO")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(PastaMax)
        If Mid(TblCons("PastaAcesso"), A, 1) <> "X" Then PastaOk(A) = False
    Next A
    '*****************************************************************************************************************************
    TxtCodigo.Enabled = True
    If PastaOk(1) = True Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        TxtClasse.Enabled = True
        TxtGrupo.Enabled = True
        TxtEspecificacao.Enabled = True
        TxtCadastro.Enabled = True
        TxtAtivo.Enabled = True
        TxtNaoComercializavel.Enabled = True
        TxtNome.Enabled = True
        TxtReferencia.Enabled = True
        TxtNomeReduzido.Enabled = True
        TxtCapacidade.Enabled = True
        TxtUnidade.Enabled = True
        TxtEan.Enabled = True
        TxtEan13.Enabled = True
        TxtDum14.Enabled = True
        TxtVinculo.Enabled = True
        TxtNomeComplementar.Enabled = True
    End If
    If PastaOk(2) = True Then
        '************************************************************************************************************************
        '***************************************** CONTROLES 2 ******************************************************************
        '************************************************************************************************************************
        TxtPesoLiquido.Enabled = True
        TxtPesoBruto.Enabled = True
        TxtArmazenagem.Enabled = True
        TxtPlanilha.Enabled = True
        TxtEtiquetaQtd.Enabled = True
        TxtEtiquetaTipo.Enabled = True
        TxtCompraFator.Enabled = True
        TxtConversorFator.Enabled = True
        TxtConversorUnidade.Enabled = True
        TxtVolume.Enabled = True
    End If
    If PastaOk(3) = True Then
        '************************************************************************************************************************
        '***************************************** COMPRAS 3 ********************************************************************
        '************************************************************************************************************************
        TxtMinimo.Enabled = True
        TxtMaximo.Enabled = True
        TxtCompraTmpRep.Enabled = True
        TxtGiro.Enabled = True
        TxtAssociado.Enabled = True
        TxtCompraMinima.Enabled = True
        TxtDescAtacado.Enabled = True
        TxtCompraFilial.Enabled = True
        TxtRecebeDevolve.Enabled = True
        TxtMinMaxCalc.Enabled = True
        TxtCompraSeguranca.Enabled = True
    End If
    If PastaOk(4) = True Then
        '************************************************************************************************************************
        '***************************************** FISCAIS 4 ********************************************************************
        '************************************************************************************************************************
        ListaPVV.Enabled = True
        ListaPauta.Enabled = True
        TxtPautaUF.Enabled = True
        TxtDecreto.Enabled = True
        TxtDepartamento.Enabled = True
        TxtSituacao.Enabled = True
        TxtSituacaoFE.Enabled = True
        TxtCreditoIcms.Enabled = True
        TxtDebitoIpi.Enabled = True
        TxtCreditoPis.Enabled = True
        TxtCreditoPisPer.Enabled = True
        TxtCreditoCofins.Enabled = True
        TxtCreditoCofinsPer.Enabled = True
        TxtSintegraIpi.Enabled = True
        TxtSintegraIcm.Enabled = True
        TxtSintegraReducao.Enabled = True
        TxtIbama.Enabled = True
        TxtVendaME.Enabled = True
        TxtCf.Enabled = True
        TxtDip.Enabled = True
    End If
    If PastaOk(5) = True Then
        '************************************************************************************************************************
        '***************************************** DEMANDA 5 ********************************************************************
        '************************************************************************************************************************
    End If
    If PastaOk(6) = True Then
        '************************************************************************************************************************
        '***************************************** CUSTOS 6 *********************************************************************
        '************************************************************************************************************************
        TxtReposicao.Enabled = True
        TxtCustoBase.Enabled = True
        TxtFrete.Enabled = True
        TxtFreteValor.Enabled = True
        TxtIpi.Enabled = True
        TxtIpiValor.Enabled = True
        TxtIcms.Enabled = True
        TxtIcmsValor.Enabled = True
        TxtDesconto.Enabled = True
        TxtDescontoNF.Enabled = True
        TxtDescontoMercadoria.Enabled = True
        TxtDescontoValor.Enabled = True
        TxtCustoFinal.Enabled = True
        TxtCustoIcms.Enabled = True
        TxtCustoPrazo.Enabled = True
        TxtCustoVista.Enabled = True
        TxtCustoDevolucao.Enabled = True
        TxtCustoTransferencia.Enabled = True
    End If
    If PastaOk(7) = True Then
        '************************************************************************************************************************
        '***************************************** VENDAS 7 *********************************************************************
        '************************************************************************************************************************
        TxtMargem.Enabled = True
        TxtVenda.Enabled = True
        TxtDataajuste.Enabled = True
        TxtPromocao.Enabled = True
        TxtCoefPreco.Enabled = True
        TxtCampanha.Enabled = True
        TxtCampanha2.Enabled = True
        TxtLista.Enabled = True
        TxtComissaoTabela.Enabled = True
        TxtTabelado.Enabled = True
        TxtSetor.Enabled = True
        TxtTabela.Enabled = True
    End If
    If PastaOk(8) = True Then
        '************************************************************************************************************************
        '***************************************** ESTOQUES 8 *******************************************************************
        '************************************************************************************************************************
        TxtGemsSaida.Enabled = True
        TxtNaoTrocaFor.Enabled = True
        TxtNaoTrocaCli.Enabled = True
        'TxtCustomedio.Enabled = True
        'TxtData.Enabled = True
        'TxtEstoque.Enabled = True
    End If
    If PastaOk(9) = True Then
        '************************************************************************************************************************
        '***************************************** VINCULOS 9 *******************************************************************
        '************************************************************************************************************************
    End If
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtAtivo.Enabled = False
    TxtNaoComercializavel.Enabled = False
    TxtClasse.Enabled = False
    TxtGrupo.Enabled = False
    TxtEspecificacao.Enabled = False
    TxtNome.Enabled = False
    TxtReferencia.Enabled = False
    TxtNomeReduzido.Enabled = False
    TxtNomeComplementar.Enabled = False
    TxtCapacidade.Enabled = False
    TxtUnidade.Enabled = False
    TxtEan.Enabled = False
    TxtEan13.Enabled = False
    TxtDum14.Enabled = False
    TxtVinculo.Enabled = False
    TxtPesoLiquido.Enabled = False
    TxtPesoBruto.Enabled = False
    TxtArmazenagem.Enabled = False
    TxtMinimo.Enabled = False
    TxtMaximo.Enabled = False
    TxtPlanilha.Enabled = False
    TxtEtiquetaQtd.Enabled = False
    TxtEtiquetaTipo.Enabled = False
    TxtCompraFator.Enabled = False
    TxtConversorFator.Enabled = False
    TxtConversorUnidade.Enabled = False
    TxtVolume.Enabled = False
    TxtCompraMinima.Enabled = False
    TxtDescAtacado.Enabled = False
    TxtCompraFilial.Enabled = False
    TxtRecebeDevolve.Enabled = False
    TxtMinMaxCalc.Enabled = False
    TxtCompraSeguranca.Enabled = False
    TxtCompraTmpRep.Enabled = False
    TxtCadastro.Enabled = False
    TxtGiro.Enabled = False
    TxtAssociado.Enabled = False
    ListaPVV.Enabled = False
    ListaPauta.Enabled = False
    TxtPautaUF.Enabled = False
    TxtDecreto.Enabled = False
    TxtDepartamento.Enabled = False
    TxtSituacao.Enabled = False
    TxtSituacaoFE.Enabled = False
    TxtCreditoIcms.Enabled = False
    TxtDebitoIpi.Enabled = False
    TxtCreditoPis.Enabled = False
    TxtCreditoPisPer.Enabled = False
    TxtCreditoCofins.Enabled = False
    TxtCreditoCofinsPer.Enabled = False
    TxtIbama.Enabled = False
    TxtSintegraIpi.Enabled = False
    TxtSintegraIcm.Enabled = False
    TxtSintegraReducao.Enabled = False
    TxtVendaME.Enabled = False
    TxtCf.Enabled = False
    TxtDip.Enabled = False
    TxtReposicao.Enabled = False
    TxtCustoBase.Enabled = False
    TxtFrete.Enabled = False
    TxtFreteValor.Enabled = False
    TxtIpi.Enabled = False
    TxtIpiValor.Enabled = False
    TxtIcms.Enabled = False
    TxtIcmsValor.Enabled = False
    TxtDesconto.Enabled = False
    TxtDescontoValor.Enabled = False
    TxtDescontoNF.Enabled = False
    TxtDescontoMercadoria.Enabled = False
    TxtCustoFinal.Enabled = False
    TxtCustoIcms.Enabled = False
    TxtCustoPrazo.Enabled = False
    TxtCustoVista.Enabled = False
    TxtCustoDevolucao.Enabled = False
    TxtCustoTransferencia.Enabled = False
    TxtMargem.Enabled = False
    TxtVenda.Enabled = False
    TxtDataajuste.Enabled = False
    TxtPromocao.Enabled = False
    TxtCoefPreco.Enabled = False
    TxtCampanha.Enabled = False
    TxtCampanha2.Enabled = False
    TxtTabela.Enabled = False
    TxtLista.Enabled = False
    TxtComissaoTabela.Enabled = False
    TxtTabelado.Enabled = False
    TxtSetor.Enabled = False
    TxtGemsSaida.Enabled = False
    TxtNaoTrocaFor.Enabled = False
    TxtNaoTrocaCli.Enabled = False
    TxtCustomedio.Enabled = False
    TxtData.Enabled = False
    TxtEstoque.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TblCadProduto("Codigo"))
    Set TblCadProdutoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoAux("Codigo"))) Then TxtCodigo = TblCadProdutoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoAux("Ativo"))) Then TxtAtivo = TblCadProdutoAux("Ativo") Else TxtAtivo = ""
    If Not (IsNull(TblCadProdutoAux("NaoComercializavel"))) Then TxtNaoComercializavel = TblCadProdutoAux("NaoComercializavel") Else TxtNaoComercializavel = ""
    If Not (IsNull(TblCadProdutoAux("Especie"))) Then TxtEspecie = TblCadProdutoAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCadProdutoAux("Classe"))) Then TxtClasse = TblCadProdutoAux("Classe") Else TxtClasse = ""
    If Not (IsNull(TblCadProdutoAux("Grupo"))) Then TxtGrupo = TblCadProdutoAux("Grupo") Else TxtGrupo = ""
    If Not (IsNull(TblCadProdutoAux("Especificacao"))) Then TxtEspecificacao = TblCadProdutoAux("Especificacao") Else TxtEspecificacao = ""
    If Not (IsNull(TblCadProdutoAux("Nome"))) Then TxtNome = TblCadProdutoAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadProdutoAux("Referencia"))) Then TxtReferencia = TblCadProdutoAux("Referencia") Else TxtReferencia = ""
    If Not (IsNull(TblCadProdutoAux("NomeReduzido"))) Then TxtNomeReduzido = TblCadProdutoAux("NomeReduzido") Else TxtNomeReduzido = ""
    If Not (IsNull(TblCadProdutoAux("NomeComplementar"))) Then TxtNomeComplementar = TblCadProdutoAux("NomeComplementar") Else TxtNomeComplementar = ""
    If Not (IsNull(TblCadProdutoAux("Capacidade"))) Then TxtCapacidade = TblCadProdutoAux("Capacidade") Else TxtCapacidade = ""
    If Not (IsNull(TblCadProdutoAux("Unidade"))) Then TxtUnidade = TblCadProdutoAux("Unidade") Else TxtUnidade = ""
    If Not (IsNull(TblCadProdutoAux("Ean"))) Then TxtEan = TblCadProdutoAux("Ean") Else TxtEan = "0000000000000"
    If Not (IsNull(TblCadProdutoAux("Ean13"))) Then TxtEan13 = TblCadProdutoAux("Ean13") Else TxtEan13 = "0000000000000"
    If Not (IsNull(TblCadProdutoAux("Dum14"))) Then TxtDum14 = TblCadProdutoAux("Dum14") Else TxtDum14 = "00000000000000"
    If Not (IsNull(TblCadProdutoAux("Vinculo"))) Then TxtVinculo = TblCadProdutoAux("Vinculo") Else TxtVinculo = TxtCodigo
    If Not (IsNull(TblCadProdutoAux("PesoLiquido"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("PesoLiquido"): Mascara: TxtPesoLiquido = MascRet Else TxtPesoLiquido = "0,000"
    If Not (IsNull(TblCadProdutoAux("PesoBruto"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("PesoBruto"): Mascara: TxtPesoBruto = MascRet Else TxtPesoBruto = "0,000"
    If Not (IsNull(TblCadProdutoAux("Armazenagem"))) Then TxtArmazenagem = TblCadProdutoAux("Armazenagem") Else TxtArmazenagem = ""
    If Not (IsNull(TblCadProdutoAux("Minimo"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("Minimo"): Mascara: TxtMinimo = MascRet Else TxtMinimo = "0,000"
    If Not (IsNull(TblCadProdutoAux("Maximo"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("Maximo"): Mascara: TxtMaximo = MascRet Else TxtMaximo = "0,000"
    If Not (IsNull(TblCadProdutoAux("Planilha"))) Then TxtPlanilha = TblCadProdutoAux("Planilha") Else TxtPlanilha = "0000"
    If Not (IsNull(TblCadProdutoAux("EtiquetaTipo"))) Then TxtEtiquetaTipo = TblCadProdutoAux("EtiquetaTipo") Else TxtEtiquetaTipo = "V"
    If Not (IsNull(TblCadProdutoAux("EtiquetaQtd"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("EtiquetaQtd"): Mascara: TxtEtiquetaQtd = MascRet Else TxtEtiquetaQtd = "0,000": TxtEtiquetaTipo = "V"
    If Not (IsNull(TblCadProdutoAux("CompraFator"))) Then MascTip = "99999#,######": MascCpo = TblCadProdutoAux("CompraFator"): Mascara: TxtCompraFator = MascRet Else TxtCompraFator = "0,000"
    If Not (IsNull(TblCadProdutoAux("ConversorFator"))) Then MascTip = "99999#,######": MascCpo = TblCadProdutoAux("ConversorFator"): Mascara: TxtConversorFator = MascRet Else TxtConversorFator = "0,000"
    If Not (IsNull(TblCadProdutoAux("ConversorUnidade"))) Then TxtConversorUnidade = TblCadProdutoAux("ConversorUnidade") Else TxtConversorUnidade = TxtUnidade
    If Not (IsNull(TblCadProdutoAux("Volume"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("Volume"): Mascara: TxtVolume = MascRet Else TxtVolume = "0,000"
    If Not (IsNull(TblCadProdutoAux("CompraMinima"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("CompraMinima"): Mascara: TxtCompraMinima = MascRet Else TxtCompraMinima = "0,000"
    If Not (IsNull(TblCadProdutoAux("DescAtacado"))) Then MascTip = "99#,##": MascCpo = TblCadProdutoAux("DescAtacado"): Mascara: TxtDescAtacado = MascRet Else TxtDescAtacado = "0,00"
    If Not (IsNull(TblCadProdutoAux("CompraFilial"))) Then TxtCompraFilial = TblCadProdutoAux("CompraFilial")
    If Not (IsNull(TblCadProdutoAux("RecebeDevolve"))) Then TxtRecebeDevolve = TblCadProdutoAux("RecebeDevolve")
    If Not (IsNull(TblCadProdutoAux("MinMaxCalc"))) Then TxtMinMaxCalc = TblCadProdutoAux("MinMaxCalc")
    If Not (IsNull(TblCadProdutoAux("Compraseguranca"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAux("Compraseguranca"): Mascara: TxtCompraSeguranca = MascRet Else TxtCompraSeguranca = "0,000"
    If Not (IsNull(TblCadProdutoAux("CompraTmpRep"))) Then TxtCompraTmpRep = TblCadProdutoAux("CompraTmpRep") Else TxtCompraTmpRep = "0"
    If Not (IsNull(TblCadProdutoAux("Cadastro"))) Then MascTip = "##/##/####": MascCpo = TblCadProdutoAux("Cadastro"): Mascara: TxtCadastro = MascRet Else TxtCadastro = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    If Not (IsNull(TblCadProdutoAux("Giro"))) Then MascTip = "999#": MascCpo = TblCadProdutoAux("Giro"): Mascara: TxtGiro = MascRet Else TxtGiro = "0"
    If Not (IsNull(TblCadProdutoAux("Associado"))) Then MascTip = "####": MascCpo = TblCadProdutoAux("Associado"): Mascara: TxtAssociado = MascRet Else TxtAssociado = "0000"
    If Not (IsNull(TblCadProdutoAux("Decreto"))) Then TxtDecreto = TblCadProdutoAux("Decreto")
    If Not (IsNull(TblCadProdutoAux("Departamento"))) Then TxtDepartamento = TblCadProdutoAux("Departamento")
    If Not (IsNull(TblCadProdutoAux("Situacao"))) Then TxtSituacao = TblCadProdutoAux("Situacao")
    If Not (IsNull(TblCadProdutoAux("SituacaoFE"))) Then TxtSituacaoFE = TblCadProdutoAux("SituacaoFE")
    If Not (IsNull(TblCadProdutoAux("CreditoIcms"))) Then TxtCreditoIcms = TblCadProdutoAux("CreditoIcms")
    If Not (IsNull(TblCadProdutoAux("DebitoIpi"))) Then TxtDebitoIpi = TblCadProdutoAux("DebitoIpi")
    If Not (IsNull(TblCadProdutoAux("CreditoPis"))) Then TxtCreditoPis = TblCadProdutoAux("CreditoPis")
    If Not (IsNull(TblCadProdutoAux("CreditoCofins"))) Then TxtCreditoCofins = TblCadProdutoAux("CreditoCofins")
    If Not (IsNull(TblCadProdutoAux("CreditoPisPer"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("CreditoPisPer"): Mascara: TxtCreditoPisPer = MascRet
    If Not (IsNull(TblCadProdutoAux("CreditoCofinsPer"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("CreditoCofinsPer"): Mascara: TxtCreditoCofinsPer = MascRet
    If Not (IsNull(TblCadProdutoAux("SintegraIpi"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("SintegraIpi"): Mascara: TxtSintegraIpi = MascRet
    If Not (IsNull(TblCadProdutoAux("SintegraIcm"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("SintegraIcm"): Mascara: TxtSintegraIcm = MascRet
    If Not (IsNull(TblCadProdutoAux("SintegraReducao"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("SintegraReducao"): Mascara: TxtSintegraReducao = MascRet
    If Not (IsNull(TblCadProdutoAux("Ibama"))) Then TxtIbama = TblCadProdutoAux("Ibama")
    If Not (IsNull(TblCadProdutoAux("VendaME"))) Then TxtVendaME = TblCadProdutoAux("VendaME")
    If Not (IsNull(TblCadProdutoAux("CF"))) Then TxtCf = TblCadProdutoAux("CF")
    If Not (IsNull(TblCadProdutoAux("Dip"))) Then TxtDip = TblCadProdutoAux("Dip")
    If Not (IsNull(TblCadProdutoAux("Reposicao"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("Reposicao"): Mascara: TxtReposicao = MascRet Else TxtReposicao = "0,00"
    If Not (IsNull(TblCadProdutoAux("ReposicaoCx"))) Then MascTip = "999999#,##": MascCpo = TblCadProdutoAux("ReposicaoCx"): Mascara: TxtReposicaoCx = MascRet Else TxtReposicaoCx = "0,00"
    If Not (IsNull(TblCadProdutoAux("CustoBase"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("CustoBase"): Mascara: TxtCustoBase = MascRet Else TxtCustoBase = "0,00"
    If Not (IsNull(TblCadProdutoAux("Frete"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Frete"): Mascara: TxtFrete = MascRet Else TxtFrete = "0,00"
    If Not (IsNull(TblCadProdutoAux("FreteValor"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("FreteValor"): Mascara: TxtFreteValor = MascRet Else TxtFreteValor = "0,00"
    If Not (IsNull(TblCadProdutoAux("Ipi"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Ipi"): Mascara: TxtIpi = MascRet Else TxtIpi = "0,00"
    If Not (IsNull(TblCadProdutoAux("IpiValor"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("IpiValor"): Mascara: TxtIpiValor = MascRet Else: TxtIpiValor = "0,00"
    If Not (IsNull(TblCadProdutoAux("Icm"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Icm"): Mascara: TxtIcms = MascRet Else TxtIcms = "0,00"
    If Not (IsNull(TblCadProdutoAux("IcmValor"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("IcmValor"): Mascara: TxtIcmsValor = MascRet Else TxtIcmsValor = "0,00"
    If Not (IsNull(TblCadProdutoAux("Desconto"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Desconto"): Mascara: TxtDesconto = MascRet Else TxtDesconto = "0,00"
    If Not (IsNull(TblCadProdutoAux("DescontoValor"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("DescontoValor"): Mascara: TxtDescontoValor = MascRet Else TxtDescontoValor = "0,00"
    If Not (IsNull(TblCadProdutoAux("DescontoNF"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("DescontoNF"): Mascara: TxtDescontoNF = MascRet Else TxtDescontoNF = "0,00"
    If Not (IsNull(TblCadProdutoAux("DescontoMercadoria"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("DescontoMercadoria"): Mascara: TxtDescontoMercadoria = MascRet Else TxtDescontoMercadoria = "0,00"
    If Not (IsNull(TblCadProdutoAux("CustoFinal"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("CustoFinal"): Mascara: TxtCustoFinal = MascRet Else TxtCustoFinal = "0,00"
    If Not (IsNull(TblCadProdutoAux("CustoIcms"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("CustoIcms"): Mascara: TxtCustoIcms = MascRet Else TxtCustoIcms = "0,00"
    If Not (IsNull(TblCadProdutoAux("Custoprazo"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("Custoprazo"): Mascara: TxtCustoPrazo = MascRet Else TxtCustoPrazo = "0,00"
    If Not (IsNull(TblCadProdutoAux("Custovista"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("Custovista"): Mascara: TxtCustoVista = MascRet Else TxtCustoVista = "0,00"
    If Not (IsNull(TblCadProdutoAux("CustoDevolucao"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("CustoDevolucao"): Mascara: TxtCustoDevolucao = MascRet Else TxtCustoDevolucao = "0,00"
    If Not (IsNull(TblCadProdutoAux("CustoTransferencia"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoAux("CustoTransferencia"): Mascara: TxtCustoTransferencia = MascRet Else TxtCustoTransferencia = "0,00"
    If Not (IsNull(TblCadProdutoAux("Margem"))) Then MascTip = "99#,##": MascCpo = TblCadProdutoAux("Margem"): Mascara: TxtMargem = MascRet Else TxtMargem = "0,00"
    If Not (IsNull(TblCadProdutoAux("Venda"))) Then MascTip = "999999#,##": MascCpo = TblCadProdutoAux("Venda"): Mascara: TxtVenda = MascRet Else TxtVenda = "0,00"
    If Not (IsNull(TblCadProdutoAux("Dataajuste"))) Then TxtDataajuste = TblCadProdutoAux("Dataajuste") Else TxtDataajuste = ""
    If Not (IsNull(TblCadProdutoAux("Promocao"))) Then MascTip = "999#,##": MascCpo = TblCadProdutoAux("Promocao"): Mascara: TxtPromocao = MascRet Else TxtPromocao = "0,00"
    If Not (IsNull(TblCadProdutoAux("CoefPreco"))) Then MascTip = "999#,#####": MascCpo = TblCadProdutoAux("CoefPreco"): Mascara: TxtCoefPreco = MascRet Else TxtCoefPreco = "1,00000"
    If Not (IsNull(TblCadProdutoAux("Campanha"))) Then TxtCampanha = TblCadProdutoAux("Campanha") Else TxtCampanha = ""
    If Not (IsNull(TblCadProdutoAux("Campanha2"))) Then TxtCampanha2 = TblCadProdutoAux("Campanha2") Else TxtCampanha2 = ""
    If Not (IsNull(TblCadProdutoAux("Lista"))) Then TxtLista = TblCadProdutoAux("Lista") Else TxtLista = ""
    If Not (IsNull(TblCadProdutoAux("ComissaoTabela"))) Then TxtComissaoTabela = TblCadProdutoAux("ComissaoTabela") Else TxtComissaoTabela = ""
    If Not (IsNull(TblCadProdutoAux("Tabelado"))) Then TxtTabelado = TblCadProdutoAux("Tabelado") Else TxtTabelado = ""
    If Not (IsNull(TblCadProdutoAux("Setor"))) Then TxtSetor = TblCadProdutoAux("Setor") Else TxtSetor = ""
    If Not (IsNull(TblCadProdutoAux("GemsSaida"))) Then TxtGemsSaida = TblCadProdutoAux("GemsSaida") Else TxtGemsSaida = ""
    If Not (IsNull(TblCadProdutoAux("NaoTrocaFor"))) Then TxtNaoTrocaFor = TblCadProdutoAux("NaoTrocaFor") Else TxtNaoTrocaFor = ""
    If Not (IsNull(TblCadProdutoAux("NaoTrocaCli"))) Then TxtNaoTrocaCli = TblCadProdutoAux("NaoTrocaCli") Else TxtNaoTrocaCli = ""
    If Not (IsNull(TblCadProdutoAux("Tabela"))) Then MascTip = "999999#,##": MascCpo = TblCadProdutoAux("Tabela"): Mascara: TxtTabela = MascRet
    OptFrete(MVal(TblCadProdutoAux("FreteTipo"))).Value = True
    LogTab = False: If TxtTabelado = "X" Then LogTab = True
    DescricaoVinculo
    DescricaoClasse
    DescricaoGrupo
    DescricaoEspecificacao
    DescricaoUnidade
    DescricaoPlanilha
    DescricaoAssociado
    DescricaoReferencia
    DescricaoConversorUnidade
    DescricaoDip
    DescricaoSetor
    Estoques
    Set TblCons = Nothing
    LblNavegacao = TxtCodigo + "   " + TxtNome + " [" + CStr(MVal(TxtCompraFator)) + " " + LblUnConversor + " = " + CStr(MVal(TxtConversorFator)) + " " + TxtConversorUnidade + "]"
    Codigo = TxtCodigo
    On Error Resume Next
    TxtReposicaoCx = Val(Replace(TxtReposicao, ",", ".")) * Val(Replace(TxtCompraFator, ",", ".")) / Val(Replace(TxtConversorFator, ",", ".")) + 0.00009
    MascTip = "999999#,##": MascCpo = MVal(TxtReposicaoCx): Mascara: TxtReposicaoCx = MascRet
    '*****************************************************************************************************************************
    '********************************************* DECRETO **********************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoDecreto " + Chr(13)
    SQL = SQL + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "  ORDER BY Data DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDecreto.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtDecreto.AddItem (TblCons("Decreto") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    DescricaoDecreto
    '*****************************************************************************************************************************
    '********************************************* DEPARTAMENTO *****************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoDeptoHis " + Chr(13)
    SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "  ORDER BY Inicio DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtDepartamento.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtDepartamento.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    DescricaoDepartamento
    '*****************************************************************************************************************************
    '********************************************* SITUAÇÃO *********************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoSTrib " + Chr(13)
    SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "  ORDER BY Inicio DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtSituacao.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtSituacao.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    DescricaoSituacao
    '*****************************************************************************************************************************
    '********************************************* SITUAÇÃO FE ******************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoSTribFE " + Chr(13)
    SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "  ORDER BY Inicio DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtSituacaoFE.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TxtSituacaoFE.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    DescricaoSituacaoFE
    '*****************************************************************************************************************************
    '********************************************* PVV **********************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoPvv " + Chr(13)
    SQL = SQL + "  WHERE " + Chr(13)
    SQL = SQL + "  Codigo = " + MSqlStr(TxtCodigo)
    SQL = SQL + "  ORDER BY Data DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaPVV.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaPVV.AddItem (MFormat(TblCons("IVA"), "99#,##") + " " + MFormat(TblCons("Pvv"), "999999#,##") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")))
            If ListaPVV = "" Then ListaPVV = MFormat(TblCons("IVA"), "99#,##") + " " + MFormat(TblCons("Pvv"), "999999#,##") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ClassificarListaPvv
    '*****************************************************************************************************************************
    '********************************************* PAUTA ************************************************************************
    '*****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoPautaTmp"
    SQL = SQL + " SELECT * FROM CadProdutoPauta WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Ler_Pauta ("SP")
    '*****************************************************************************************************************************
    CustoProduto
    DisplayDemanda
    Screen.MousePointer = 0
End Sub
Private Sub TxtPautaUF_Change()
    UfPauta = TxtPautaUF
End Sub
'*********************************************************************************************************************************
Private Sub TxtPautaUF_KeyPress(KeyAscii As Integer)
   TxtPautaUF_Click
   If Trim(TxtPautaUF) = "" Then
      Msg = MsgBox("Deseja realmente elimitar todas AS Pautas deste Produto  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
      If Msg = vbYes Then
         SQL = " DELETE CadProdutoPautaTmp" + Chr(13)
         SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
         AbreTabela.SqlSELECT (SQL)
      End If
   End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtPautaUF_Click()
    '*****************************************************************************************************************************
    SQL = " DELETE CadProdutoPautaTmp" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND   UF = " + MSqlStr(UfPauta)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If ListaPauta.Visible = True Then
          For A = 0 To ListaPauta.ListCount - 1
              Icms = Left(ListaPauta.List(A), 10)
              Ipi = Mid(ListaPauta.List(A), 12, 10)
              DataPauta = Mid(ListaPauta.List(A), 23, 10)
              SQL = " INSERT INTO CadProdutoPautaTmp "
              SQL = SQL + " (UF,Codigo,Icms,Ipi,Data)"
              SQL = SQL + " VALUES ("
              SQL = SQL + " " + MSqlStr(UfPauta) + ", "
              SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
              SQL = SQL + " " + MSqlNum(Icms) + ", "
              SQL = SQL + " " + MSqlNum(Ipi) + ", "
              SQL = SQL + " " + MSqlDat(DataPauta) + ")"
              AbreTabela.SqlSELECT (SQL)
          Next A
    End If
    '*****************************************************************************************************************************
    Ler_Pauta (TxtPautaUF)
    ListaPauta.SetFocus
End Sub
'*********************************************************************************************************************************
Public Function Ler_Pauta(Optional ByVal UF As String = "SP")
    '*****************************************************************************************************************************
    TxtPautaUF = UF
    '*****************************************************************************************************************************
    ListaPauta.Clear
    ListaPauta = ""
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoPautaTmp " + Chr(13)
    SQL = SQL + "  WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "  AND   UF = " + MSqlStr(UF) + Chr(13)
    SQL = SQL + "  ORDER BY Data DESC"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaPauta.AddItem (MFormat(TblCons("Icms"), "9999#,####") + " " + MFormat(TblCons("Ipi"), "999#,#####") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")))
            If ListaPauta = "" Then ListaPauta = MFormat(TblCons("Icms"), "9999#,####") + " " + MFormat(TblCons("Ipi"), "999#,#####") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ClassificarListaPauta
    UfPauta = TxtPautaUF
End Function
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '*****************************************************************************************************************************
    ListaEmpresa.Clear
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo , Fantasia FROM CadEmpresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
           Exit For
        End If
    Next A
    '*****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_ItemCheck(Item As Integer)
    If TabNavegacao.Tab <> 4 Then Exit Sub
    DisplayDemanda
End Sub
Private Sub ChkTodos_Click()
    DemandaOk = True
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = True
        Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
    DemandaOk = False
    DisplayDemanda
End Sub
Private Sub DisplayDemanda()
    If DemandaOk = True Then Exit Sub
    '*****************************************************************************************************************************
    Dim Tot(13) As Double
    '*****************************************************************************************************************************
    TxtListaDemanda = ""
    LblDemanda = ""
    '*****************************************************************************************************************************
    Ms = "EE"
    For Mes = 1 To 12
        If Mes <= MVal(CStr(Format(Date - 1, "MM"))) Then
           Ano = Format(Date, "YY")
           Ms = Ms + "    " + MFormat(Mes, "##") + "/" + MFormat(Ano, "##")
        Else
           Ano = Format(Date, "YY") - 1
           Ms = Ms + "    " + MFormat(Mes, "##") + "/" + MFormat(Ano, "##")
        End If
    Next Mes
    Ms = Ms + "    TOTAL"
    '*****************************************************************************************************************************
    TxtListaDemanda = TxtListaDemanda + Ms + vbCrLf
    TxtListaDemanda = TxtListaDemanda + (String(119, "-")) + vbCrLf
    '*****************************************************************************************************************************
    For A = 1 To 13: Tot(A) = 0: Next A
    '*****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
            SQL = " SELECT * FROM CadProdutoDemanda WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND   Empresa = " + MSqlStr(Left(ListaEmpresa.List(A), 2))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Ms = Left(ListaEmpresa.List(A), 2)
                Total = 0
                For Mes = 1 To 12
                    Ms = Ms + MFormat(TblCons("Mes" + MFormat(Mes, "##")), "999999#,#")
                    Total = Total + MVal(TblCons("Mes" + MFormat(Mes, "##")))
                    Tot(Mes) = Tot(Mes) + MVal(TblCons("Mes" + MFormat(Mes, "##")))
                Next Mes
                Ms = Ms + MFormat(Total, "999999#,#")
                TxtListaDemanda = TxtListaDemanda + Ms + vbCrLf
            End If
        End If
    Next A
    TxtListaDemanda = TxtListaDemanda + (String(119, "-")) + vbCrLf
    Ms = "TT"
    '*****************************************************************************************************************************
    Total = 0
    For Mes = 1 To 12
        Ms = Ms + MFormat(Tot(Mes), "999999#,#")
        Total = Total + MVal(Tot(Mes))
    Next Mes
    Ms = Ms + MFormat(Total, "999999#,#")
    TxtListaDemanda = TxtListaDemanda + Ms + vbCrLf
    TxtListaDemanda = TxtListaDemanda + (String(119, "-")) + vbCrLf
    '*****************************************************************************************************************************
    Dia = CStr(Format(Date - 1, "DD"))
    Mes = CStr(Format(Date - 1, "MM"))
    '*****************************************************************************************************************************
    If Mes = "01" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(11)) + MVal(Tot(12)) + MVal(Tot(1)) / 3: TotAno = Total / 12
    If Mes = "02" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(12)) + MVal(Tot(1)) + MVal(Tot(2)) / 3: TotAno = Total / 12
    If Mes = "03" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(1)) + MVal(Tot(2)) + MVal(Tot(3)) / 3: TotAno = Total / 12
    If Mes = "04" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(2)) + MVal(Tot(3)) + MVal(Tot(4)) / 3: TotAno = Total / 12
    If Mes = "05" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(3)) + MVal(Tot(4)) + MVal(Tot(5)) / 3: TotAno = Total / 12
    If Mes = "06" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(4)) + MVal(Tot(5)) + MVal(Tot(6)) / 3: TotAno = Total / 12
    If Mes = "07" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(5)) + MVal(Tot(6)) + MVal(Tot(7)) / 3: TotAno = Total / 12
    If Mes = "08" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(6)) + MVal(Tot(7)) + MVal(Tot(8)) / 3: TotAno = Total / 12
    If Mes = "09" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(7)) + MVal(Tot(8)) + MVal(Tot(9)) / 3: TotAno = Total / 12
    If Mes = "10" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(8)) + MVal(Tot(9)) + MVal(Tot(10)) / 3: TotAno = Total / 12
    If Mes = "11" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(9)) + MVal(Tot(10)) + MVal(Tot(11)) / 3: TotAno = Total / 12
    If Mes = "12" Then TotMes = MVal(Tot(Mes)) / Dia * 30: TotTri = MVal(Tot(10)) + MVal(Tot(11)) + MVal(Tot(12)) / 3: TotAno = Total / 12
    '*****************************************************************************************************************************
    LblDemanda = "      " + MFormat(TotMes, "9999999999#,#") + MFormat(TotTri, "9999999999#,#") + MFormat(TotAno, "9999999999#,#")
    '*****************************************************************************************************************************
End Sub
Private Sub Estoques()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  Data ," + Chr(13)
    SQL = SQL + "  Final ," + Chr(13)
    SQL = SQL + "  FinalCm, " + Chr(13)
    SQL = SQL + "  FinalTotal " + Chr(13)
    SQL = SQL + "  FROM " + Chr(13)
    SQL = SQL + "  EstMovimento" + Chr(13)
    SQL = SQL + "  WHERE " + Chr(13)
    SQL = SQL + "  Registro IN " + Chr(13)
    SQL = SQL + "              (SELECT  Max(EstMovimento.Registro) FROM  EstMovimento " + Chr(13)
    SQL = SQL + "               WHERE " + Chr(13)
    SQL = SQL + "               Produto = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "               )"
    SQL = SQL + " AND "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If Not (IsNull(TblCons("FinalCm"))) Then MascTip = "999999#,####": MascCpo = TblCons("FinalCm"): Mascara: TxtCustomedio = MascRet
        If Not (IsNull(TblCons("Data"))) Then MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara: TxtData = MascRet
        If Not (IsNull(TblCons("Final"))) Then MascTip = "999999999#,###": MascCpo = TblCons("Final"): Mascara: TxtEstoque = MascRet
    End If
End Sub
Private Sub Gravar_Tabela()
     Screen.MousePointer = vbHourglass
     '*****************************************************************************************************************************
     If Opcao = "I" Then TxtAtivo = "X"
     '*****************************************************************************************************************************
     Dim Mult As Boolean
     Dim CpoTmp(99) As String
     Dim CpoDad As String
     Dim CpoMas(99) As String
     Dim CpoTxt(99) As String
     Dim CpoOk As Boolean
     NCpo = 0
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Ativo": CpoTxt(NCpo) = TxtAtivo: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "NaoComercializavel": CpoTxt(NCpo) = TxtNaoComercializavel: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Especie": CpoTxt(NCpo) = Left(TxtClasse, 1): CpoMas(NCpo) = "#"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Classe": CpoTxt(NCpo) = TxtClasse: CpoMas(NCpo) = "#####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "#####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Especificacao": CpoTxt(NCpo) = TxtEspecificacao: CpoMas(NCpo) = "###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Classificacao": CpoTxt(NCpo) = TxtClasse + "000": CpoMas(NCpo) = "A8"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Classificacaoold": CpoTxt(NCpo) = TxtClasse + "000": CpoMas(NCpo) = "A8"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A40"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Referencia": CpoTxt(NCpo) = TxtReferencia: CpoMas(NCpo) = "A15"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Nomereduzido": CpoTxt(NCpo) = TxtNomeReduzido: CpoMas(NCpo) = "A20"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Nomecomplementar": CpoTxt(NCpo) = TxtNomeComplementar: CpoMas(NCpo) = "A255"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Capacidade": CpoTxt(NCpo) = TxtCapacidade: CpoMas(NCpo) = "A15"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Unidade": CpoTxt(NCpo) = TxtUnidade: CpoMas(NCpo) = "A2"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Ean": CpoTxt(NCpo) = TxtEan: CpoMas(NCpo) = "#############"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Ean13": CpoTxt(NCpo) = TxtEan13: CpoMas(NCpo) = "#############"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Dum14": CpoTxt(NCpo) = TxtDum14: CpoMas(NCpo) = "##############"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Vinculo": CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "#####-#"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Pesoliquido": CpoTxt(NCpo) = TxtPesoLiquido: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Pesobruto": CpoTxt(NCpo) = TxtPesoBruto: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Armazenagem": CpoTxt(NCpo) = TxtArmazenagem: CpoMas(NCpo) = "A15"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Minimo": CpoTxt(NCpo) = TxtMinimo: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Maximo": CpoTxt(NCpo) = TxtMaximo: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Planilha": CpoTxt(NCpo) = TxtPlanilha: CpoMas(NCpo) = "####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Etiquetaqtd": CpoTxt(NCpo) = TxtEtiquetaQtd: CpoMas(NCpo) = "99999#.######"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Etiquetatipo": CpoTxt(NCpo) = TxtEtiquetaTipo: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Conversorfator": CpoTxt(NCpo) = TxtConversorFator: CpoMas(NCpo) = "99999#.######"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Compraminima": CpoTxt(NCpo) = TxtCompraMinima: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "DescAtacado": CpoTxt(NCpo) = TxtDescAtacado: CpoMas(NCpo) = "99999#.##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CompraFilial": CpoTxt(NCpo) = TxtCompraFilial: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "RecebeDevolve": CpoTxt(NCpo) = TxtRecebeDevolve: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "MinMaxCalc": CpoTxt(NCpo) = TxtMinMaxCalc: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Compraseguranca": CpoTxt(NCpo) = TxtCompraSeguranca: CpoMas(NCpo) = "99999999999#.###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Compratmprep": CpoTxt(NCpo) = TxtCompraTmpRep: CpoMas(NCpo) = "999#"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Reposicao": CpoTxt(NCpo) = TxtReposicao: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "ReposicaoCx": CpoTxt(NCpo) = TxtReposicaoCx: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CustoBase": CpoTxt(NCpo) = TxtCustoBase: CpoMas(NCpo) = "9999#.##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Frete": CpoTxt(NCpo) = TxtFrete: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "FreteValor": CpoTxt(NCpo) = TxtFreteValor: CpoMas(NCpo) = "9999999999#.####"
     For A = 0 To 3
         If OptFrete(A).Value = True Then
             NCpo = NCpo + 1: CpoTmp(NCpo) = "FreteTipo": CpoTxt(NCpo) = CStr(A): CpoMas(NCpo) = "A1": Exit For
         End If
     Next A
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Ipi": CpoTxt(NCpo) = TxtIpi: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiValor": CpoTxt(NCpo) = TxtIpiValor: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Icm": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmValor": CpoTxt(NCpo) = TxtIcmsValor: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "DescontoValor": CpoTxt(NCpo) = TxtDescontoValor: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "DescontoNF": CpoTxt(NCpo) = TxtDescontoNF: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "DescontoMercadoria": CpoTxt(NCpo) = TxtDescontoMercadoria: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CustoFinal": CpoTxt(NCpo) = TxtCustoFinal: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CustoIcms": CpoTxt(NCpo) = TxtCustoIcms: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Custoprazo": CpoTxt(NCpo) = TxtCustoPrazo: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Custovista": CpoTxt(NCpo) = TxtCustoVista: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CustoDevolucao": CpoTxt(NCpo) = TxtCustoDevolucao: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CustoTransferencia": CpoTxt(NCpo) = TxtCustoTransferencia: CpoMas(NCpo) = "9999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Margem": CpoTxt(NCpo) = TxtMargem: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Venda": CpoTxt(NCpo) = TxtVenda: CpoMas(NCpo) = "9999999999#.##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Dataajuste": CpoTxt(NCpo) = TxtDataajuste: CpoMas(NCpo) = "##/##/####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Promocao": CpoTxt(NCpo) = TxtPromocao: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CoefPreco": CpoTxt(NCpo) = TxtCoefPreco: CpoMas(NCpo) = "999#.#####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Campanha": CpoTxt(NCpo) = TxtCampanha: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Campanha2": CpoTxt(NCpo) = TxtCampanha2: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Lista": CpoTxt(NCpo) = TxtLista: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "ComissaoTabela": CpoTxt(NCpo) = TxtComissaoTabela: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Tabelado": CpoTxt(NCpo) = TxtTabelado: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Setor": CpoTxt(NCpo) = TxtSetor: CpoMas(NCpo) = "##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "GemsSaida": CpoTxt(NCpo) = TxtGemsSaida: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "NaoTrocaFor": CpoTxt(NCpo) = TxtNaoTrocaFor: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "NaoTrocaCli": CpoTxt(NCpo) = TxtNaoTrocaCli: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Decreto": CpoTxt(NCpo) = Left(TxtDecreto, 4): CpoMas(NCpo) = "A4"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Departamento": CpoTxt(NCpo) = Left(TxtDepartamento, 2): CpoMas(NCpo) = "##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Situacao": CpoTxt(NCpo) = Left(TxtSituacao, 3): CpoMas(NCpo) = "###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "SituacaoFE": CpoTxt(NCpo) = Left(TxtSituacaoFE, 3): CpoMas(NCpo) = "###"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoIcms": CpoTxt(NCpo) = TxtCreditoIcms: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "DebitoIPI": CpoTxt(NCpo) = TxtDebitoIpi: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoPis": CpoTxt(NCpo) = TxtCreditoPis: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoPisPer": CpoTxt(NCpo) = TxtCreditoPisPer: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoCofins": CpoTxt(NCpo) = TxtCreditoCofins: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "SintegraIpi": CpoTxt(NCpo) = TxtSintegraIpi: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "SintegraIcm": CpoTxt(NCpo) = TxtSintegraIcm: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "SintegraReducao": CpoTxt(NCpo) = TxtSintegraReducao: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Ibama": CpoTxt(NCpo) = TxtIbama: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "VendaME": CpoTxt(NCpo) = TxtVendaME: CpoMas(NCpo) = "A1"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoCofinsPer": CpoTxt(NCpo) = TxtCreditoCofinsPer: CpoMas(NCpo) = "999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "CF": CpoTxt(NCpo) = TxtCf: CpoMas(NCpo) = "A3"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Dip": CpoTxt(NCpo) = TxtDip: CpoMas(NCpo) = "A8"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Cadastro": CpoTxt(NCpo) = TxtCadastro: CpoMas(NCpo) = "##/##/####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Tabela": CpoTxt(NCpo) = TxtTabela: CpoMas(NCpo) = "9999999999#.##"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Giro": CpoTxt(NCpo) = TxtGiro: CpoMas(NCpo) = "999#"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Associado": CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Conversorunidade": CpoTxt(NCpo) = TxtConversorUnidade: CpoMas(NCpo) = "A2"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Volume": CpoTxt(NCpo) = TxtVolume: CpoMas(NCpo) = "999999999#.####"
     NCpo = NCpo + 1: CpoTmp(NCpo) = "Comprafator": CpoTxt(NCpo) = TxtCompraFator: CpoMas(NCpo) = "99999#.######"
     If Opcao = "E" Then
         Screen.MousePointer = vbHourglass
         '************************************************************************************************************************
         Me.Caption = "Excluindo Armazenagem...": DoEvents
         SQL = " DELETE CadProdutoArmazenagem WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Custo...": DoEvents
         SQL = " DELETE CadProdutoCusto WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Demanda...": DoEvents
         SQL = " DELETE CadProdutoDemanda WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Mix...": DoEvents
         SQL = " DELETE CadProdutoMix WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Campanha...": DoEvents
         SQL = " DELETE CadProdutoCampanha WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Validade...": DoEvents
         SQL = " DELETE CadProdutoValidade WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Plu...": DoEvents
         SQL = " DELETE CadProdutoCustoPlu WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Decreto..": DoEvents
         SQL = " DELETE CadProdutoDecreto WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo CadProdutoDeptoHis..": DoEvents
         SQL = " DELETE CadProdutoDeptoHis WHERE Produto BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo CadProdutoSTrib..": DoEvents
         SQL = " DELETE CadProdutoSTrib WHERE Produto BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo CadProdutoSTribFE..": DoEvents
         SQL = " DELETE CadProdutoSTribFE WHERE Produto BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo Iva/Pvv...": DoEvents
         SQL = " DELETE CadProdutoPvv WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo o Produto...": DoEvents
         SQL = " DELETE CadProduto WHERE  Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Excluindo o Pauta...": DoEvents
         SQL = " DELETE CadProdutoPauta WHERE  Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = Titulo
         '************************************************************************************************************************
         Screen.MousePointer = 0
         Exit Sub
     End If
     '*****************************************************************************************************************************
     If ListaPVV.Visible = False Then
         Me.Caption = "Excluindo Iva/Pvv...": DoEvents
         SQL = " DELETE CadProdutoPvv WHERE Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
     End If
     '************************************************************************************************************************
     If ListaPauta.Visible = True Then
         Me.Caption = "Excluindo o Pauta...": DoEvents
         SQL = " DELETE CadProdutoPauta WHERE  Codigo BETWEEN " + MSqlStr(Left(TxtCodigo, 5) + "-0") + " AND " + MSqlStr(Left(TxtCodigo, 5) + "-9")
         AbreTabela.SqlSELECT (SQL)
     End If
     '*****************************************************************************************************************************
     '********************************************* PAUTA ************************************************************************
     '*****************************************************************************************************************************
     SQL = " DELETE CadProdutoPautaTmp" + Chr(13)
     SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
     SQL = SQL + " AND   UF = " + MSqlStr(TxtPautaUF)
     AbreTabela.SqlSELECT (SQL)
     '*****************************************************************************************************************************
     If ListaPauta.Visible = True Then
         For A = 0 To ListaPauta.ListCount - 1
             Icms = Left(ListaPauta.List(A), 10)
             Ipi = Mid(ListaPauta.List(A), 12, 10)
             DataPauta = Mid(ListaPauta.List(A), 23, 10)
             SQL = " INSERT INTO CadProdutoPautaTmp "
             SQL = SQL + " (UF,Codigo,Icms,Ipi,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(TxtPautaUF) + ", "
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlNum(Icms) + ", "
             SQL = SQL + " " + MSqlNum(Ipi) + ", "
             SQL = SQL + " " + MSqlDat(DataPauta) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
     End If
     '*****************************************************************************************************************************
     If Opcao = "I" Then
         Screen.MousePointer = vbHourglass
         '************************************************************************************************************************
         '***************************************** MULTIUSUARIO *****************************************************************
         '************************************************************************************************************************
         Mult = False
10
         SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtCodigo) + " FOR UPDATE"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             Set TblCons = Nothing
             Mult = True
             SQL = " SELECT Codigo" + Chr(13)
             SQL = SQL + " FROM (" + Chr(13)
             SQL = SQL + "       SELECT Codigo FROM CodigoPadrao" + Chr(13)
             If ProdutoAlmoxaridado = True Then
                 SQL = SQL + "       WHERE Codigo > " + AspTip + "79999-9" + AspTip + Chr(13)
             End If
             SQL = SQL + "       MINUS" + Chr(13)
             SQL = SQL + "       SELECT Codigo FROM CadProduto" + Chr(13)
             SQL = SQL + "      )" + Chr(13)
             SQL = SQL + " WHERE ROWNUM = 1"
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             TxtCodigo = TblCons(0)
             If CpoTxt(18) = CpoTxt(1) Then CpoTxt(18) = TblCons(0) 'Vinculo
             CpoTxt(1) = TblCons(0)                                 'Codigo
             Set TblCons = Nothing
             GoTo 10
         End If
         Set TblCons = Nothing
         SQL = " INSERT INTO CadProduto(" + Chr(13)
         CpoOk = False
         For A = 1 To NCpo
             If Trim(CpoTxt(A)) <> "" Then
                 If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                 CpoOk = True
                 SQL = SQL + CpoTmp(A)
             End If
         Next A
         SQL = SQL + " , " + Chr(13)
         SQL = SQL + " UltimaAlteracao"
         SQL = SQL + " )" + Chr(13)
         SQL = SQL + " VALUES (" + Chr(13)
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
         SQL = SQL + " , " + Chr(13)
         MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
         SQL = SQL + MascRetSql
         SQL = SQL + " )" + Chr(13)
         '************************************************************************************************************************
         ErrPk = True
         AbreTabela.SqlSELECT (SQL)
         If ErrPk = True Then GoTo 10
         ErrPk = False
         Screen.MousePointer = 0
         If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
         '************************************************************************************************************************
         '***************************************** DECRETOS *********************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoDecreto WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtDecreto.ListCount - 1
             Decreto = Left(TxtDecreto.List(A), 4)
             Inicio = Right(TxtDecreto.List(A), 10)
             SQL = " INSERT INTO CadProdutoDecreto "
             SQL = SQL + " (Codigo,Decreto,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ","
             SQL = SQL + " " + MSqlStr(Decreto) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** DEPARTAMENTO *****************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoDeptoHis WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtDepartamento.ListCount - 1
             Departamento = Left(TxtDepartamento.List(A), 2)
             Inicio = Right(TxtDepartamento.List(A), 10)
             SQL = " INSERT INTO CadProdutoDeptoHis "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(Departamento) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** SITUAÇÃO *********************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoSTrib WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtSituacao.ListCount - 1
             Situacao = Left(TxtSituacao.List(A), 3)
             Inicio = Right(TxtSituacao.List(A), 10)
             SQL = " INSERT INTO CadProdutoSTrib "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(Situacao) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** SITUAÇÃO FE ******************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoSTribFE WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtSituacao.ListCount - 1
             SituacaoFe = Left(TxtSituacao.List(A), 3)
             Inicio = Right(TxtSituacao.List(A), 10)
             SQL = " INSERT INTO CadProdutoSTribFE "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(SituacaoFe) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** PVV **************************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPvv WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To ListaPVV.ListCount - 1
             Iva = Left(ListaPVV.List(A), 6)
             Pvv = Mid(ListaPVV.List(A), 7, 11)
             DataPvv = Mid(ListaPVV.List(A), 19, 10)
             SQL = " INSERT INTO CadProdutoPvv "
             SQL = SQL + " (Codigo,IVA,Pvv,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlNum(Iva) + ", "
             SQL = SQL + " " + MSqlNum(Pvv) + ", "
             SQL = SQL + " " + MSqlDat(DataPvv) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** PAUTA ************************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPautaTmp" + Chr(13)
         SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
         SQL = SQL + " AND   UF = " + MSqlStr(TxtPautaUF)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         If ListaPauta.Visible = True Then
              For A = 0 To ListaPauta.ListCount - 1
                  Icms = Left(ListaPauta.List(A), 10)
                  Ipi = Mid(ListaPauta.List(A), 12, 10)
                  DataPauta = Mid(ListaPauta.List(A), 23, 10)
                  SQL = " INSERT INTO CadProdutoPautaTmp "
                  SQL = SQL + " (UF,Codigo,Icms,Ipi,Data)"
                  SQL = SQL + " VALUES ("
                  SQL = SQL + " " + MSqlStr(TxtPautaUF) + ", "
                  SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
                  SQL = SQL + " " + MSqlNum(Icms) + ", "
                  SQL = SQL + " " + MSqlNum(Ipi) + ", "
                  SQL = SQL + " " + MSqlDat(DataPauta) + ")"
                  AbreTabela.SqlSELECT (SQL)
              Next A
         End If
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPauta WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         SQL = " INSERT INTO CadProdutoPauta "
         SQL = SQL + " SELECT * FROM CadProdutoPautaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         AtualizarAtribuicao
         '************************************************************************************************************************
         Exit Sub
     End If
     If Opcao <> "I" Then
         Screen.MousePointer = vbHourglass
         SQL = "UPDATE CadProduto SET " + Chr(13)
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
         SQL = SQL + " , " + Chr(13)
         SQL = SQL + " UltimaAlteracao = "
         MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
         SQL = SQL + MascRetSql
         SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         '***************************************** DECRETOS *********************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoDecreto WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtDecreto.ListCount - 1
             Decreto = Left(TxtDecreto.List(A), 4)
             Inicio = Right(TxtDecreto.List(A), 10)
             SQL = " INSERT INTO CadProdutoDecreto "
             SQL = SQL + " (Codigo,Decreto,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ","
             SQL = SQL + " " + MSqlStr(Decreto) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** DEPARTAMENTO *****************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoDeptoHis WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtDepartamento.ListCount - 1
             Departamento = Left(TxtDepartamento.List(A), 2)
             Inicio = Right(TxtDepartamento.List(A), 10)
             SQL = " INSERT INTO CadProdutoDeptoHis "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(Departamento) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** SITUAÇÃO *********************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoSTrib WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtSituacao.ListCount - 1
             Situacao = Left(TxtSituacao.List(A), 3)
             Inicio = Right(TxtSituacao.List(A), 10)
             SQL = " INSERT INTO CadProdutoSTrib "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(Situacao) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** SITUAÇÃO FE ******************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoSTribFE WHERE Produto =" + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To TxtSituacao.ListCount - 1
             SituacaoFe = Left(TxtSituacao.List(A), 3)
             Inicio = Right(TxtSituacao.List(A), 10)
             SQL = " INSERT INTO CadProdutoSTribFE "
             SQL = SQL + " (Codigo,Produto,Inicio)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(SituacaoFe) + ","
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlDat(Inicio) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** PVV **************************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPvv WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         For A = 0 To ListaPVV.ListCount - 1
             Iva = Left(ListaPVV.List(A), 6)
             Pvv = Mid(ListaPVV.List(A), 7, 11)
             DataPvv = Mid(ListaPVV.List(A), 19, 10)
             SQL = " INSERT INTO CadProdutoPvv "
             SQL = SQL + " (Codigo,IVA,Pvv,Data)"
             SQL = SQL + " VALUES ("
             SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
             SQL = SQL + " " + MSqlNum(Iva) + ", "
             SQL = SQL + " " + MSqlNum(Pvv) + ", "
             SQL = SQL + " " + MSqlDat(DataPvv) + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
         '************************************************************************************************************************
         '***************************************** PAUTA ************************************************************************
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPautaTmp" + Chr(13)
         SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
         SQL = SQL + " AND   UF = " + MSqlStr(TxtPautaUF)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         If ListaPauta.Visible = True Then
              For A = 0 To ListaPauta.ListCount - 1
                  Icms = Left(ListaPauta.List(A), 10)
                  Ipi = Mid(ListaPauta.List(A), 12, 10)
                  DataPauta = Mid(ListaPauta.List(A), 23, 10)
                  SQL = " INSERT INTO CadProdutoPautaTmp "
                  SQL = SQL + " (UF,Codigo,Icms,Ipi,Data)"
                  SQL = SQL + " VALUES ("
                  SQL = SQL + " " + MSqlStr(TxtPautaUF) + ", "
                  SQL = SQL + " " + MSqlStr(TxtCodigo) + ", "
                  SQL = SQL + " " + MSqlNum(Icms) + ", "
                  SQL = SQL + " " + MSqlNum(Ipi) + ", "
                  SQL = SQL + " " + MSqlDat(DataPauta) + ")"
                  AbreTabela.SqlSELECT (SQL)
              Next A
         End If
         '************************************************************************************************************************
         SQL = " DELETE CadProdutoPauta WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         SQL = " INSERT INTO CadProdutoPauta "
         SQL = SQL + " SELECT * FROM CadProdutoPautaTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         AtualizarAtribuicao
         '************************************************************************************************************************
         Screen.MousePointer = 0
         Exit Sub
    End If
End Sub
Private Sub AtualizarAtribuicao()
    Screen.MousePointer = vbHourglass
    Dim ProdAlmox As Boolean
    ProdAlmox = False
    SQL = " SELECT Setor FROM CompraAlmoxSetor WHERE Setor = " + MSqlStr(TxtSetor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       ProdAlmox = True
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Estoques para AS demais Empresas."
    '*****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoEstoque " + Chr(13)
    SQL = SQL + " SELECT Codigo," + Chr(13)
    For A = 0 To 99
        SQL = SQL + MSqlStr("0")
        If A <> 99 Then
           SQL = SQL + " , " + Chr(13)
        End If
    Next A
    SQL = SQL + " FROM CadProduto" + Chr(13)
    SQL = SQL + " WHERE Codigo NOT IN (SELECT Codigo FROM CadProdutoEstoque)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Armazenagem para AS demais Empresas."
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoArmazenagem WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Me.Caption = Titulo + " Gerando Armazenagem para a Empresa : " + TblCons("Codigo")
            SQL = " INSERT INTO CadProdutoArmazenagem (" + Chr(13)
            SQL = SQL + " Codigo" + ", " + Chr(13)
            SQL = SQL + " Empresa" + ", " + Chr(13)
            SQL = SQL + " Local" + ") " + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblCons("Codigo")) + ", " + Chr(13)
            SQL = SQL + MSqlStr("000" + TblCons("Codigo")) + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Campanha para AS demais Empresas."
    '*****************************************************************************************************************************
    If ProdAlmox = False Then
        SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoCampanha WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = Titulo + " Gerando Campanha para a Empresa : " + TblCons("Codigo")
                SQL = " INSERT INTO CadProdutoCampanha (" + Chr(13)
                SQL = SQL + " Codigo" + ", " + Chr(13)
                SQL = SQL + " Empresa" + ") " + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Codigo")) + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Custos para AS demais Empresas."
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoCusto WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEmp.EOF) Then
        TblConsEmp.MoveFirst
        MascMsg = "": MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        While Not (TblConsEmp.EOF)
            Me.Caption = Titulo + " Gerando Custo para a Empresa : " + TblConsEmp("Codigo")
            SQL = " INSERT INTO CadProdutoCusto NOLOGGING (" + Chr(13)
            SQL = SQL + " Codigo" + ", " + Chr(13)
            SQL = SQL + " Empresa" + ", " + Chr(13)
            SQL = SQL + " Data" + ", " + Chr(13)
            SQL = SQL + " ReposicaoCx" + ", " + Chr(13)
            SQL = SQL + " ReposicaoUn" + ", " + Chr(13)
            SQL = SQL + " ReducaoCustoBase" + ", " + Chr(13)
            SQL = SQL + " FreteTipo" + ", " + Chr(13)
            SQL = SQL + " Frete" + ", " + Chr(13)
            SQL = SQL + " FreteValor" + ", " + Chr(13)
            SQL = SQL + " Ipi" + ", " + Chr(13)
            SQL = SQL + " IpiValor" + ", " + Chr(13)
            SQL = SQL + " Icms" + ", " + Chr(13)
            SQL = SQL + " IcmsValor" + ", " + Chr(13)
            SQL = SQL + " Desconto" + ", " + Chr(13)
            SQL = SQL + " DescontoValor" + ", " + Chr(13)
            SQL = SQL + " DescontoNf" + ", " + Chr(13)
            SQL = SQL + " DescontoMercadoria" + ", " + Chr(13)
            SQL = SQL + " Operacional" + ", " + Chr(13)
            SQL = SQL + " CustoFinal" + ", " + Chr(13)
            SQL = SQL + " CustoIcms" + ", " + Chr(13)
            SQL = SQL + " CustoPrazo" + ", " + Chr(13)
            SQL = SQL + " CustoVista" + ", " + Chr(13)
            SQL = SQL + " CustoDevolucao" + ", " + Chr(13)
            SQL = SQL + " CustoTransferencia" + ", " + Chr(13)
            SQL = SQL + " Margem" + ", " + Chr(13)
            SQL = SQL + " Venda" + ", " + Chr(13)
            SQL = SQL + " Praticado" + ", " + Chr(13)
            SQL = SQL + " Usuario" + ", " + Chr(13)
            SQL = SQL + " Ocorrencia" + ") " + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
            SQL = SQL + MSqlStr(TblConsEmp("Codigo")) + ", " + Chr(13)
            SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtReposicaoCx) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtReposicao) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoBase) + ", " + Chr(13)
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtFrete) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtFreteValor) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtIpi) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtIpiValor) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtIcms) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtIcmsValor) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtDesconto) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtDescontoValor) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtDescontoNF) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtDescontoMercadoria) + ", " + Chr(13)
            SQL = SQL + MSqlNum(CustoOper(TblConsEmp("Codigo"))) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoFinal) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoIcms) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoPrazo) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoVista) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoDevolucao) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtCustoTransferencia) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtMargem) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtVenda) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtTabela) + ", " + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + ", " + Chr(13)
            SQL = SQL + MSqlStr("IMPORTAÇÃO CADASTRO PRODUTO") + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblConsEmp.MoveNext
        Wend
    End If
    Set TblConsEmp = Nothing
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Demanda para AS demais Empresas."
    '*****************************************************************************************************************************
    If ProdAlmox = False Then
        SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoDemanda WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = Titulo + " Gerando Demanda para a Empresa : " + TblCons("Codigo")
                SQL = " INSERT INTO CadProdutoDemanda (" + Chr(13)
                SQL = SQL + " Codigo" + ", " + Chr(13)
                SQL = SQL + " Empresa" + ") " + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Codigo")) + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Mix para AS demais Empresas."
    '*****************************************************************************************************************************
    If ProdAlmox = False Then
        SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoMix WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = Titulo + " Gerando Mix para a Empresa : " + TblCons("Codigo")
                SQL = " INSERT INTO CadProdutoMix (" + Chr(13)
                SQL = SQL + " Codigo" + ", " + Chr(13)
                SQL = SQL + " Empresa" + ", " + Chr(13)
                SQL = SQL + " Mix" + ") " + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Codigo")) + ", " + Chr(13)
                SQL = SQL + MSqlStr("X") + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = "Aguarde ...  Ajustando Validade para AS demais Empresas."
    '*****************************************************************************************************************************
    If ProdAlmox = False Then
        SQL = " SELECT Codigo FROM CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("45")
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo NOT IN (SELECT Empresa FROM CadProdutoValidade WHERE Codigo = " + MSqlStr(TxtCodigo) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = Titulo + " Gerando Validade para a Empresa : " + TblCons("Codigo")
                SQL = " INSERT INTO CadProdutoValidade" + Chr(13)
                SQL = SQL + " (Codigo" + ", " + Chr(13)
                SQL = SQL + " Empresa" + ") " + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Codigo")) + ") " + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    DipPress = False
    FrmCadProdutoDemonstrativo.Visible = False
    ListaPVV.Clear
    ListaPauta.Clear
    '*****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoPautaTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    LblTipoClasse = ""
    TxtCodigo = ""
    TxtAtivo = ""
    TxtNaoComercializavel = ""
    TxtEspecie = ""
    TxtClasse = ""
    TxtGrupo = ""
    TxtEspecificacao = ""
    TxtNome = ""
    TxtReferencia = ""
    TxtNomeReduzido = ""
    TxtNomeComplementar = ""
    TxtCapacidade = ""
    TxtUnidade = ""
    TxtEan = ""
    TxtEan13 = ""
    TxtDum14 = ""
    TxtVinculo = ""
    LblVinculoDescricao = ""
    TxtPesoLiquido = ""
    TxtPesoBruto = ""
    TxtArmazenagem = ""
    TxtMinimo = ""
    TxtMaximo = ""
    TxtPlanilha = ""
    TxtEtiquetaQtd = ""
    TxtEtiquetaTipo = ""
    TxtCompraFator = ""
    LblUnConversor = ""
    TxtConversorFator = ""
    TxtConversorUnidade = ""
    TxtVolume = ""
    TxtCompraMinima = ""
    TxtDescAtacado = ""
    TxtCompraFilial = ""
    TxtRecebeDevolve = ""
    TxtMinMaxCalc = ""
    TxtCompraSeguranca = ""
    TxtCompraTmpRep = ""
    TxtCadastro = ""
    TxtGiro = ""
    TxtAssociado = ""
    TxtDecreto = ""
    LblDecretoDescricao = ""
    LblDepartamentoDescricao = ""
    TxtDepartamento = ""
    LblDepartamentoDescricao = ""
    TxtSituacao = ""
    LblSituacaoDescricao.Caption = ""
    TxtSituacaoFE = ""
    LblSituacaoFEDescricao.Caption = ""
    TxtCreditoIcms = ""
    TxtDebitoIpi = ""
    TxtCreditoPis = ""
    TxtCreditoPisPer = ""
    TxtCreditoCofins = ""
    TxtCreditoCofinsPer = ""
    TxtSintegraIpi = ""
    TxtSintegraIcm = ""
    TxtSintegraReducao = ""
    TxtIbama = ""
    TxtVendaME = ""
    TxtCf = ""
    TxtDip = ""
    TxtReposicao = ""
    TxtCustoBase = ""
    TxtFrete = ""
    TxtFreteValor = ""
    TxtIpi = ""
    TxtIpiValor = ""
    TxtIcms = ""
    TxtIcmsValor = ""
    TxtDesconto = ""
    TxtDescontoValor = ""
    TxtDescontoNF = ""
    TxtDescontoMercadoria = ""
    TxtCustoFinal = ""
    TxtCustoIcms = ""
    TxtCustoPrazo = ""
    TxtCustoVista = ""
    TxtCustoDevolucao = ""
    TxtCustoTransferencia = ""
    TxtMargem = ""
    TxtVenda = ""
    TxtDataajuste = ""
    TxtPromocao = ""
    TxtCoefPreco = ""
    TxtCampanha = ""
    TxtCampanha2 = ""
    TxtLista = ""
    TxtComissaoTabela = ""
    TxtTabelado = ""
    TxtSetor = ""
    TxtGemsSaida = ""
    TxtNaoTrocaFor = ""
    TxtNaoTrocaCli = ""
    TxtCustomedio = ""
    TxtData = ""
    TxtEstoque = ""
    TxtTabela = ""
    LblAssociadoDescricao.Caption = ""
    LblReferenciaDescricao.Caption = ""
    LblEspecieDescricao.Caption = ""
    LblClasseDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblEspecificacaoDescricao.Caption = ""
    LblPlanilhaDescricao.Caption = ""
    LblSetorDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    LblNavegacao = ""
End Sub
Private Sub CmdSimilar_Click()
    If TxtSetor = "" Then
       MsgBox "Informe o Setor de Vendas ...", vbExclamation, "Atenção !!!"
       TabNavegacao.Tab = 0
       TxtSetor.SetFocus
       Exit Sub
    End If
    TxtSimilar.Visible = True
    TxtSimilar = ""
End Sub
Private Sub TxtSimilar_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSimilar.SelStart = 0
    TxtSimilar.SelLength = Len(TxtSimilar)
    TxtSimilar.BackColor = &H80000016
End Sub
Private Sub TxtSimilar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSimilar = ""
        FocoPoint = True
        Set Foco = Me.TxtSimilar
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSimilar_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSimilar_LostFocus()
    TxtSimilar.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSimilar) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtSimilar: Mascara: TxtSimilar = MascRet
        DescricaoSimilar
    End If
End Sub
Private Sub DescricaoSimilar()
    If TxtSimilar = "" Then Exit Sub
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtSimilar)
    Set TblConsSimilar = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSimilar.EOF) Then
        TxtDecreto = TblConsSimilar("Decreto"): DescricaoDecreto
        TxtDepartamento = TblConsSimilar("Departamento"): DescricaoDepartamento
        TxtSituacao = TblConsSimilar("Situacao"): DescricaoSituacao
        TxtSituacaoFE = TblConsSimilar("SituacaoFE"): DescricaoSituacaoFE
        TxtCreditoIcms = MNull(TblConsSimilar("CreditoIcms"))
        TxtCreditoCofins = MNull(TblConsSimilar("CreditoCofins"))
        TxtDebitoIpi = MNull(TblConsSimilar("DebitoIpi"))
        TxtCreditoPis = MNull(TblConsSimilar("CreditoPis"))
        TxtCreditoPisPer = MNull(TblConsSimilar("CreditoPisPer"))
        TxtCreditoCofinsPer = MNull(TblConsSimilar("CreditoCofinsPer"))
        TxtSintegraIpi = MNull(TblConsSimilar("SintegraIpi"))
        TxtSintegraIcm = MNull(TblConsSimilar("SintegraIcm"))
        TxtSintegraReducao = MNull(TblConsSimilar("SintegraReducao"))
        TxtIbama = MNull(TblConsSimilar("Ibama"))
        TxtVendaME = MNull(TblConsSimilar("VendaME"))
        TxtCf = MNull(TblConsSimilar("CF"))
        TxtDip = MNull(TblConsSimilar("Dip"))
        Set TblConsSimilar = Nothing
        TxtSimilar.Visible = False
        MascTip = "999#,##": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
        MascTip = "999#,##": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
        '*****************************************************************************************************************************
        '********************************************* DECRETO **********************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoDecreto " + Chr(13)
        SQL = SQL + "  WHERE Codigo = " + MSqlStr(TxtSimilar) + Chr(13)
        SQL = SQL + "  ORDER BY Data DESC"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDecreto.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                TxtDecreto.AddItem (TblCons("Decreto") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        DescricaoDecreto
        '*****************************************************************************************************************************
        '********************************************* DEPARTAMENTO *****************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoDeptoHis " + Chr(13)
        SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtSimilar) + Chr(13)
        SQL = SQL + "  ORDER BY Inicio DESC"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDepartamento.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                TxtDepartamento.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        DescricaoDepartamento
        '*****************************************************************************************************************************
        '********************************************* SITUAÇÃO *********************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoSTrib " + Chr(13)
        SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtSimilar) + Chr(13)
        SQL = SQL + "  ORDER BY Inicio DESC"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtSituacao.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                TxtSituacao.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        DescricaoSituacao
        '*****************************************************************************************************************************
        '********************************************* SITUAÇÃO FE ******************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoSTribFE " + Chr(13)
        SQL = SQL + "  WHERE Produto = " + MSqlStr(TxtSimilar) + Chr(13)
        SQL = SQL + "  ORDER BY Inicio DESC"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtSituacaoFE.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                TxtSituacaoFE.AddItem (TblCons("Codigo") + " " + CStr(Format(TblCons("Inicio"), "DD/MM/YYYY")))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        DescricaoSituacaoFE
        '*****************************************************************************************************************************
        '********************************************* PVV **************************************************************************
        '*****************************************************************************************************************************
        SQL = " SELECT * FROM CadProdutoPvv " + Chr(13)
        SQL = SQL + "  WHERE " + Chr(13)
        SQL = SQL + "  Codigo = " + MSqlStr(TxtSimilar)
        SQL = SQL + "  ORDER BY Data DESC"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        ListaPVV.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaPVV.AddItem (MFormat(TblCons("IVA"), "99#,##") + " " + MFormat(TblCons("Pvv"), "999999#,##") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY")))
                If ListaPVV = "" Then ListaPVV = MFormat(TblCons("IVA"), "99#,##") + " " + MFormat(TblCons("Pvv"), "999999#,##") + " " + CStr(Format(TblCons("Data"), "DD/MM/YYYY"))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        ClassificarListaPvv
        '*****************************************************************************************************************************
        '********************************************* PAUTA ************************************************************************
        '*****************************************************************************************************************************
        SQL = " DELETE CadProdutoPautaTmp"
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoPautaTmp"
        SQL = SQL + " SELECT * FROM CadProdutoPauta WHERE Codigo = " + MSqlStr(TxtSimilar)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        SQL = "UPDATE CadProdutoPautaTmp SET Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '*****************************************************************************************************************************
        Ler_Pauta ("SP")
        '*****************************************************************************************************************************
        TxtSimilar = ""
        '*****************************************************************************************************************************
    Else
        LblDepartamentoDescricao.Caption = ""
        If TxtDepartamento <> "" Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 3
            TxtDepartamento.SetFocus
        End If
    End If
    Set TblConsSimilar = Nothing
End Sub
Private Sub Botao_Gravar()
    On Error Resume Next
    '*****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '*****************************************************************************************************************************
    If TxtCodigo = "" Then TabNavegacao.Tab = 0: TxtCodigo.SetFocus: Exit Sub
    If TxtCadastro = "" Then TabNavegacao.Tab = 0: TxtCadastro.SetFocus: Exit Sub
    'If TxtAtivo = "" Then TabNavegacao.Tab = 0: TxtAtivo.SetFocus: Exit Sub
    'If TxtNaoComercializavel = "" Then TabNavegacao.Tab = 0: TxtNaoComercializavel.SetFocus: Exit Sub
    If TxtClasse = "" Then TabNavegacao.Tab = 0: TxtClasse.SetFocus: Exit Sub
    If TxtGrupo = "" Then TabNavegacao.Tab = 0: TxtGrupo.SetFocus: Exit Sub
    If TxtEspecificacao = "" Then TabNavegacao.Tab = 0: TxtEspecificacao.SetFocus: Exit Sub
    If TxtNome = "" Then TabNavegacao.Tab = 0: TxtNome.SetFocus: Exit Sub
    'If TxtReferencia = "" Then TabNavegacao.Tab = 0 : TxtReferencia.SetFocus:TabNavegacao.Tab = 0 : Exit Sub
    If TxtNomeReduzido = "" Then TabNavegacao.Tab = 0: TxtNomeReduzido.SetFocus: Exit Sub
    'If TxtCapacidade = "" Then TabNavegacao.Tab = 0 : TxtCapacidade.SetFocus:TabNavegacao.Tab = 0 : Exit Sub
    If TxtUnidade = "" Then TabNavegacao.Tab = 0: TxtUnidade.SetFocus: Exit Sub
    If TxtSetor = "" Then TabNavegacao.Tab = 0: TxtSetor.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    If Left(TxtEan, 8) = "00000002" And Right(TxtEan, 1) = "0" Then
        TxtEan13 = "0000000000000"
    End If
    '*****************************************************************************************************************************
    If Left(TxtEan13, 8) = "00000002" And Right(TxtEan13, 1) = "0" Then
        TxtEan = "0000000000000"
    End If
    '*****************************************************************************************************************************
    'If TxtEan = "" Then TabNavegacao.Tab = 0 : TxtEan.SetFocus:TabNavegacao.Tab = 0 : Exit Sub
    'If TxtEan13 = "" Then TabNavegacao.Tab = 0 : TxtEan13.SetFocus:TabNavegacao.Tab = 0 : Exit Sub
    'If TxtDum14 = "" Then TabNavegacao.Tab = 0 : TxtDum14.SetFocus:TabNavegacao.Tab = 0 : Exit Sub
    If TxtVinculo = "" Then TabNavegacao.Tab = 0: TxtVinculo.SetFocus: TabNavegacao.Tab = 0: Exit Sub
    If TxtNomeComplementar = "" Then TabNavegacao.Tab = 0: TxtNomeComplementar.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    '********************************************* CONTROLES 2 ******************************************************************
    '*****************************************************************************************************************************
    If TxtPesoLiquido = "" Then TxtPesoLiquido = "0,000"
    If TxtPesoBruto = "" Then TxtPesoBruto = "0,000"
    'If TxtArmazenagem = "" Then TabNavegacao.Tab = 1 : TxtArmazenagem.SetFocus : Exit Sub
    'If TxtPlanilha = "" Then TabNavegacao.Tab = 1 : TxtPlanilha.SetFocus : Exit Sub
    If TxtEtiquetaQtd = "" Then TxtEtiquetaQtd = "0": TxtEtiquetaTipo = "V"
    If TxtEtiquetaTipo = "" Then TxtEtiquetaTipo = "V"
    If TxtEtiquetaTipo = "I" And MVal(TxtEtiquetaQtd) = 0 Then TxtEtiquetaQtd = "1"
    If TxtCompraFator = "" Then TxtCompraFator = "1,00000000"
    If TxtConversorFator = "" Then TxtConversorFator = "1,00000000"
    If TxtConversorUnidade = "" Then TxtConversorUnidade = TxtUnidade
    If TxtVolume = "" Then TxtVolume = "1,0000"
    '*****************************************************************************************************************************
    '********************************************* COMPRAS 3 ********************************************************************
    '*****************************************************************************************************************************
    If TxtMinimo = "" Then TxtMinimo = "0,000"
    If TxtMaximo = "" Then TxtMaximo = "0,000"
    If TxtCompraTmpRep = "" Then TxtCompraTmpRep = "0"
    If TxtGiro = "" Then TxtGiro = "0"
    If TxtAssociado = "" Then TxtAssociado = "0000"
    If TxtCompraMinima = "" Then TxtCompraMinima = "0"
    If TxtDescAtacado = "" Then TxtDescAtacado = "0"
   'If TxtCompraFilial = "" Then TxtDescAtacado = ""
   'If TxtRecebeDevolve = "" Then TxtDescAtacado = ""
   'If TxtMinMaxCalc = "" Then TxtDescAtacado = ""
    If TxtCompraSeguranca = "" Then TxtCompraSeguranca = "0"
    '*****************************************************************************************************************************
    '********************************************* FISCAIS 4 ********************************************************************
    '*****************************************************************************************************************************
    If TxtDecreto = "" Then TabNavegacao.Tab = 3: TxtDecreto.SetFocus: Exit Sub
    If TxtDepartamento = "" Then TabNavegacao.Tab = 3: TxtDepartamento.SetFocus: Exit Sub
    If TxtSituacao = "" Then TxtSituacao = "000": TabNavegacao.Tab = 3: TxtSituacao.SetFocus: Exit Sub
    If TxtSituacaoFE = "" Then TxtSituacaoFE = "000": TabNavegacao.Tab = 3: TxtSituacaoFE.SetFocus: Exit Sub
    'If TxtCreditoIcms = "" Then TabNavegacao.Tab = 3: TxtCreditoIcms.SetFocus: Exit Sub
    'If TxtDebitoIpi = "" Then TabNavegacao.Tab = 3: TxtDebitoIpi.SetFocus: Exit Sub
    'If TxtCreditoPis = "" Then TabNavegacao.Tab = 3: TxtCreditoPis.SetFocus: Exit Sub
    'If TxtCreditoPisPer = "" Then TabNavegacao.Tab = 3: TxtCreditoPisPer.SetFocus: Exit Sub
    'If TxtCreditoCofins = "" Then TabNavegacao.Tab = 3: TxtCreditoCofins.SetFocus: Exit Sub
    'If TxtCreditoCofinsPer = "" Then TabNavegacao.Tab = 3: TxtCreditoCofinsPer.SetFocus: Exit Sub
    If TxtSintegraIpi = "" Then TabNavegacao.Tab = 3: TxtSintegraIpi.SetFocus: Exit Sub
    If TxtSintegraIcm = "" Then TabNavegacao.Tab = 3: TxtSintegraIcm.SetFocus: Exit Sub
    If TxtSintegraReducao = "" Then TabNavegacao.Tab = 3: TxtSintegraReducao.SetFocus: Exit Sub
    'If TxtIbama = "" Then TabNavegacao.Tab = 3: TxtIbama.SetFocus: Exit Sub
    'If TxtVendaMe = "" Then TabNavegacao.Tab = 3: TxtVendaMe.SetFocus: Exit Sub
    If TxtCf = "" And TxtCf.Visible = True Then TabNavegacao.Tab = 3: TxtCf.SetFocus: Exit Sub
    If TxtCf = "" And TxtCf.Visible = False Then TxtCf = "000"
    If TxtDip = "" Then TabNavegacao.Tab = 3: TxtDip.SetFocus: Exit Sub
    If ListaPVV.Visible = True And MVal(TxtDip) = 0 Then TabNavegacao.Tab = 3: TxtDip.SetFocus: Exit Sub
    If LogPauta <> "X" And ListaPVV.ListCount = 0 Then
        If ListaPVV.Visible = True And ListaPVV.ListCount = 0 Then TabNavegacao.Tab = 3: ListaPVV.SetFocus: Exit Sub
        If ListaPVV.Visible = True And ListaPVV.ListCount = 0 Then TabNavegacao.Tab = 3: ListaPVV.SetFocus: Exit Sub
        If ListaPVV.Visible = True Then
            Iva = Left(ListaPVV, 6)
            Pvv = Mid(ListaPVV, 7, 11)
            If MVal(Iva) = 0 And MVal(Pvv) = 0 Then
               TabNavegacao.Tab = 3: ListaPVV.SetFocus: Exit Sub
            End If
        End If
    Else
        If ListaPauta.Visible = True And MVal(TxtDip) = 0 Then TabNavegacao.Tab = 3: TxtDip.SetFocus: Exit Sub
        If ListaPauta.Visible = True And ListaPauta.ListCount = 0 And Trim(TxtPautaUF) <> "" Then TabNavegacao.Tab = 3: ListaPauta.SetFocus: Exit Sub
        If Trim(TxtPautaUF) <> "" Then
            If ListaPauta.Visible = True Then
                Icms = Left(ListaPauta, 10)
                Ipi = Mid(ListaPauta, 12, 10)
                If MVal(Icms) = 0 Or MVal(Ipi) = 0 Then
                   TabNavegacao.Tab = 3: ListaPauta.SetFocus: Exit Sub
                End If
            End If
        End If
    End If
    '*****************************************************************************************************************************
    '********************************************* DEMANDA 5 ********************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '********************************************* CUSTOS 6 *********************************************************************
    '*****************************************************************************************************************************
    If TxtReposicao = "" Then TabNavegacao.Tab = 5: TxtReposicao.SetFocus: Exit Sub
    If TxtCustoBase = "" Then TxtCustoBase = "0,000"
    If TxtFrete = "" Then TabNavegacao.Tab = 5: TxtFrete.SetFocus: Exit Sub
    If TxtFreteValor = "" Then TabNavegacao.Tab = 5: TxtFreteValor.SetFocus: Exit Sub
    If TxtIpi = "" Then TabNavegacao.Tab = 5: TxtIpi.SetFocus: Exit Sub
    If TxtIpiValor = "" Then TabNavegacao.Tab = 5: TxtIpiValor.SetFocus: Exit Sub
    If TxtIcms = "" Then TabNavegacao.Tab = 5: TxtIcms.SetFocus: Exit Sub
    If TxtIcmsValor = "" Then TabNavegacao.Tab = 5: TxtIcmsValor.SetFocus: Exit Sub
    If TxtDesconto = "" Then TabNavegacao.Tab = 5: TxtDesconto.SetFocus: Exit Sub
    If TxtDescontoValor = "" Then TabNavegacao.Tab = 5: TxtDescontoValor.SetFocus: Exit Sub
    If TxtDescontoNF = "" Then TabNavegacao.Tab = 5: TxtDescontoNF.SetFocus: Exit Sub
    If TxtDescontoMercadoria = "" Then TabNavegacao.Tab = 5: TxtDescontoMercadoria.SetFocus: Exit Sub
    If TxtCustoFinal = "" Then TabNavegacao.Tab = 5: TxtCustoFinal.SetFocus: Exit Sub
    If TxtCustoIcms = "" Then TabNavegacao.Tab = 5: TxtCustoIcms.SetFocus: Exit Sub
    If TxtCustoPrazo = "" Then TabNavegacao.Tab = 5: TxtCustoPrazo.SetFocus: Exit Sub
    If TxtCustoVista = "" Then TabNavegacao.Tab = 5: TxtCustoVista.SetFocus: Exit Sub
    If TxtCustoDevolucao = "" Then TabNavegacao.Tab = 5: TxtCustoDevolucao.SetFocus: Exit Sub
    If TxtCustoTransferencia = "" Then TabNavegacao.Tab = 5: TxtCustoTransferencia.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    '********************************************* VENDAS 7 *********************************************************************
    '*****************************************************************************************************************************
    'If TxtMargem = "" Then TabNavegacao.Tab = 6 : TxtMargem.SetFocus : Exit Sub
    'If TxtVenda = "" Then TabNavegacao.Tab = 6 : TxtVenda.SetFocus : Exit Sub
    'If TxtDataajuste = "" Then TabNavegacao.Tab = 6 : TxtDataajuste.SetFocus : Exit Sub
    'If TxtPromocao = "" Then TabNavegacao.Tab = 6 : TxtPromocao.SetFocus : Exit Sub
    'If TxtCoefPreco = "" Then TabNavegacao.Tab = 6 : TxtCoefPreco.SetFocus : Exit Sub
    'If TxtCampanha = "" Then TabNavegacao.Tab = 6 : TxtCampanha.SetFocus : Exit Sub
    'If TxtCampanha2 = "" Then TabNavegacao.Tab = 6 : TxtCampanha2.SetFocus : Exit Sub
    'If TxtLista = "" Then TabNavegacao.Tab = 6 : TxtLista.SetFocus : Exit Sub
    'If TxtComissaoTabela = "" Then TabNavegacao.Tab = 6 : TxtComissaoTabela.SetFocus : Exit Sub
    'If TxtTabelado = "" Then TabNavegacao.Tab = 6 : TxtTabelado.SetFocus : Exit Sub
    '*****************************************************************************************************************************
    '********************************************* ESTOQUES 8 *******************************************************************
    '*****************************************************************************************************************************
    'If TxtGemsSaida = "" Then TabNavegacao.Tab = 7 : TxtGemsSaida.SetFocus : Exit Sub
    'If TxtNaoTrocaFor = "" Then TabNavegacao.Tab = 7 : TxtNaoTrocaFor.SetFocus : Exit Sub
    'If TxtNaoTrocaCli = "" Then TabNavegacao.Tab = 7 : TxtNaoTrocaCli.SetFocus : Exit Sub
    'If TxtCustomedio = "" Then TabNavegacao.Tab = 7 : TxtCustomedio.SetFocus : Exit Sub
    'If TxtData = "" Then TabNavegacao.Tab = 7 : TxtData.SetFocus : Exit Sub
    'If TxtEstoque = "" Then TabNavegacao.Tab = 7 : TxtEstoque.SetFocus : Exit Sub
    'If TxtTabela = "" Then TabNavegacao.Tab = 7 : TxtTabela.SetFocus : Exit Sub
     '*****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If TblWorkEmp("Empresa") > "50" Then
        Me.Hide
        MsgBox "SELECIONE A EMPRESA <= 50 ...", vbExclamation, "Atenção!!!"
        FrmMnuWorkEmp.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        CmdDuplicar.Visible = True
        CmdDuplicar.Height = 850
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        ProdutoAlmoxaridado = False
        Me.Hide
        Msg = MsgBox("Produtos de Almoxarifado  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        Me.Show: DoEvents
        If Msg = vbYes Then ProdutoAlmoxaridado = True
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
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelCadProduto.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProduto.Show
    End If
    If Button.Key = "CmdCusto" Then
        Opcao = "U"
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdImportar" Then
        FrmCadProdutoImportar.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdDemo_Click()
    FrmCadProdutoDemonstrativo.Visible = True
    CustoProduto
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            TblCadProduto.MoveFirst
            TblCadProduto.Find "Codigo = " + MSqlStr(TxtCodigo)
            If Not (TblCadProduto.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
        If TxtNaoComercializavel = "X" Then
           NaoComercializavel
        End If
    End If
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If MVal(TxtCodigo) = 0 Then Exit Sub
    '*********************************************************************
    AnalisarEan
    '*********************************************************************
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If TxtNaoComercializavel = "X" And (Opcao = "I" Or Opcao = "A") Then
       NaoComercializavel
    End If
    Limpa_Campos
10
    Gravar.Enabled = False
    TabNavegacao.Tab = 0
    TxtCodigo.SetFocus
End Sub
Private Sub NaoComercializavel()
    OpcaoOld = Opcao
    For LoopDac = 0 To 9
        If Right(TxtCodigo, 1) <> CStr(LoopDac) Then
           TxtCodigo = Left(TxtCodigo, 6) + CStr(LoopDac): DoEvents
           Codigo = TxtCodigo
            SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
            SQL = SQL + "  WHERE " + Chr(13)
            SQL = SQL + "  Codigo = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
               Opcao = "I"
            End If
            Set TblCons = Nothing
           Gravar_Tabela
           Opcao = OpcaoOld
        End If
    Next LoopDac
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadProduto.MoveFirst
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
    If TblCadProduto.BOF Then Exit Sub
    TblCadProduto.MovePrevious
    If TblCadProduto.BOF Then Exit Sub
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
    If TblCadProduto.EOF Then Exit Sub
    TblCadProduto.MoveNext
    If TblCadProduto.EOF Then Exit Sub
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
    TblCadProduto.MoveLast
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
    TblCadProduto.MoveFirst
    TblCadProduto.Move CLng(Navega.SelStart) - 1
    If Navega.SelStart = 0 Then
        TblCadProduto.MoveFirst
    End If
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Count(*) FROM CadProduto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 0
    Navega.Max = TblCons(0)
    Set TblCons = Nothing
    SQL = " SELECT Codigo FROM CadProduto ORDER BY Codigo"
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TblCadProduto.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo_Click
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
    SQL = " SELECT Count(*) FROM CadProduto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 0
    Navega.Max = TblCons(0)
    Set TblCons = Nothing
    SQL = " SELECT Codigo FROM CadProduto ORDER BY Nome"
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    TblCadProduto.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo_Click
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TabNavegacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 8 Then
        Prod = TxtCodigo
        If Prod = "" Then Exit Sub
        '************************************************************************************************************************
        SQL = " SELECT Vinculo FROM CadProduto WHERE Codigo  = " + MSqlStr(Prod)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo = " + MSqlStr("X") + Chr(13)
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            CodigoVinculado = TblConsVinc("Vinculo")
            If TblConsVinc.EOF Then
                Set TblConsVinc = Nothing
                Exit Sub
            End If
        End If
        Set TblConsVinc = Nothing
        '************************************************************************************************************************
        ListaProdutoVinculado.Clear
        '************************************************************************************************************************
        SQL = " SELECT Codigo,Vinculo,NomeComplementar,Classe,Grupo,Especificacao,Setor,Reposicao FROM CadProduto WHERE (Vinculo = " + MSqlStr(Prod) + " AND   Codigo <> Vinculo) OR Vinculo = " + MSqlStr(TxtVinculo)
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            TblConsVinc.MoveFirst
            While Not (TblConsVinc.EOF)
                Ms = ""
                Ms = Ms + Left(MNull(TblConsVinc("NomeComplementar")) + Space(50), 50) + " "
                Ms = Ms + TblConsVinc("Codigo") + " "
                Ms = Ms + TblConsVinc("Vinculo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Grupo") + " "
                Ms = Ms + TblConsVinc("Classe") + " "
                Ms = Ms + TblConsVinc("Especificacao") + " "
                Ms = Ms + TblConsVinc("Setor") + " "
                MascTip = "999#.##": MascCpo = TblConsVinc("Reposicao"): Mascara
                Ms = Ms + MascRet
                ListaProdutoVinculado.AddItem (Ms)
                TblConsVinc.MoveNext
            Wend
        End If
        Set TblConsVinc = Nothing
        '************************************************************************************************************************
        ListaProdutoVinculadoDisp.Clear
        '************************************************************************************************************************
        SQL = " SELECT Codigo,Vinculo,NomeComplementar,Classe,Grupo,Especificacao,Setor,Reposicao FROM CadProduto "
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Ativo = " + MSqlStr("X") + Chr(13)
        If ListaProdutoVinculado.ListCount <> 0 Then
            SQL = SQL + " AND " + Chr(13)
            For A = 0 To ListaProdutoVinculado.ListCount - 1
                If A = 0 Then
                    SQL = SQL + " Codigo NOT IN ("
                End If
                SQL = SQL + AspTip + Mid(ListaProdutoVinculado.List(A), 52, 7) + AspTip
                If A <> ListaProdutoVinculado.ListCount - 1 Then
                    SQL = SQL + " ,"
                Else
                    SQL = SQL + " )"
                End If
            Next A
        End If
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Grupo = " + AspTip + TxtGrupo + AspTip
        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVinc.EOF) Then
            TblConsVinc.MoveFirst
            While Not (TblConsVinc.EOF)
                Okk = True
                For AA = 0 To ListaProdutoVinculado.ListCount - 1
                    If Mid(ListaProdutoVinculado.List(0), 52, 7) = TblConsVinc("Codigo") Then
                        Okk = False
                        Exit For
                    End If
                Next AA
                If Okk = True Then
                    Ms = ""
                    Ms = Ms + Left(MNull(TblConsVinc("NomeComplementar")) + Space(50), 50) + " "
                    Ms = Ms + TblConsVinc("Codigo") + " "
                    Ms = Ms + TblConsVinc("Vinculo") + " "
                    Ms = Ms + TblConsVinc("Classe") + " "
                    Ms = Ms + TblConsVinc("Grupo") + " "
                    Ms = Ms + TblConsVinc("Classe") + " "
                    Ms = Ms + TblConsVinc("Especificacao") + " "
                    Ms = Ms + TblConsVinc("Setor") + " "
                    MascTip = "999#.##": MascCpo = TblConsVinc("Reposicao"): Mascara
                    Ms = Ms + MascRet
                    ListaProdutoVinculadoDisp.AddItem (Ms)
                End If
                TblConsVinc.MoveNext
            Wend
        End If
        Set TblConsVinc = Nothing
    End If
End Sub
Private Sub ListaProdutoVinculado_DblClick()
    Lista = ListaProdutoVinculado
    If Lista = "" Then Exit Sub
    ListaProdutoVinculadoDisp.AddItem (Lista)
    ListaProdutoVinculado.RemoveItem (ListaProdutoVinculado.ListIndex)
    ListaProdutoVinculado.SetFocus
End Sub
Private Sub ListaProdutoVinculadoDisp_DblClick()
    Lista = ListaProdutoVinculadoDisp
    If Lista = "" Then Exit Sub
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        CodVinculo = Mid(ListaProdutoVinculado.List(A), 60, 7)
        If CodCabeca = CodVinculo Then
            CodMestre = CodCabeca
            Exit For
        End If
    Next A
    Lista = Left(Lista, 59) + CodMestre + Mid(Lista, 67)
    ListaProdutoVinculado.AddItem (Lista)
    ListaProdutoVinculadoDisp.RemoveItem (ListaProdutoVinculadoDisp.ListIndex)
    ListaProdutoVinculadoDisp.SetFocus
End Sub
Private Sub CmdGravarVinculo_Click()
    Screen.MousePointer = vbHourglass
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        CodVinculo = Mid(ListaProdutoVinculado.List(A), 60, 7)
        If CodCabeca = CodVinculo Then
            CodMestre = CodCabeca
            Exit For
        End If
    Next A
    If CodMestre = "" Then
        CodMestre = TxtCodigo
    End If
    For A = 0 To ListaProdutoVinculado.ListCount - 1
        CodCabeca = Mid(ListaProdutoVinculado.List(A), 52, 7)
        If CodMestre = "" Then CodMestre = CodCabeca
        SQL = " UPDATE CadProduto SET " + Chr(13)
        SQL = SQL + " Vinculo = " + MSqlStr(CodMestre) + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(CodCabeca)
        AbreTabela.SqlSELECT (SQL)
    Next A
    If ListaProdutoVinculadoDisp.ListCount <> 0 Then
        For A = 0 To ListaProdutoVinculadoDisp.ListCount - 1
            CodCabeca = Mid(ListaProdutoVinculadoDisp.List(A), 52, 7)
            CodVinculo = Mid(ListaProdutoVinculadoDisp.List(A), 60, 7)
            If CodVinculo = CodMestre Then
                SQL = " UPDATE CadProduto SET " + Chr(13)
                SQL = SQL + " Vinculo = " + MSqlStr(CodCabeca) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodCabeca)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
    End If
    Screen.MousePointer = 0
    MsgBox "Gravado com Sucesso !!!", vbExclamation, "Atenção !!!"
End Sub
Private Sub CmdEstoqueOk_Click()
    CmdOkEfetivar.SetFocus
End Sub
Private Sub CmdEstoqueOk_KeyPress(KeyAscii As Integer)
    CmdOkEfetivar.SetFocus
End Sub
Private Sub CmdDuplicar_Click()
    CodigoDuplicar = TxtCodigo
    CmdDuplicar.Height = 540
    TxtDuplicar.Visible = True
    TxtDuplicar = ""
    TxtDuplicar.SetFocus
End Sub
Private Sub TxtDuplicar_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDuplicar.SelStart = 0
    TxtDuplicar.SelLength = Len(TxtDuplicar)
    TxtDuplicar.BackColor = &H80000016
End Sub
Private Sub TxtDuplicar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDuplicar = ""
        FocoPoint = True
        Set Foco = Me.TxtDuplicar
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDuplicar_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDuplicar_LostFocus()
    TxtDuplicar.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDuplicar) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDuplicar: Mascara: TxtDuplicar = MascRet
        DescricaoDuplicar
    End If
End Sub
Private Sub DescricaoDuplicar()
    If TxtDuplicar = "" Then Exit Sub
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtDuplicar)
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProduto.EOF) Then
        TxtCodigo = TxtDuplicar
        Ler_Tabela
        '************************************************************************************************************************
        TxtDuplicar = ""
        '************************************************************************************************************************
        CmdDuplicar.Height = 850
        TxtDuplicar.Visible = False
        TxtCodigo = CodigoDuplicar
        TxtCadastro = CStr(TblWorkEmp("Data"))
        TxtDum14 = "000000000000000"
        TxtEan = "0000000000000"
        TxtEan13 = "0000000000000"
        TxtClasse.SetFocus
    Else
        MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtDuplicar.SetFocus
    End If
    Set TblConsDuplicar = Nothing
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        If ProdutoAlmoxaridado = True Then
           TxtCodigo = PSqlCodDisp("CadProduto", , "79999-9")
        Else
           TxtCodigo = PSqlCodDisp("CadProduto")
        End If
        Screen.MousePointer = 0
    End If
    If (TxtCodigo <> "" And Mid(TxtCodigo, 6, 1) <> "-") Or TxtCodigo = "00000-0" Then
      TxtCodigo = ""
    End If
    MensStatusBar "[F1]-Grid  [F5]-Referência"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProdutoRef.Show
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If MVal(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    If Opcao <> "I" Then
        If Len(TxtCodigo) <> 0 Then
            If Len(TxtCodigo) = 8 Then
                SQL = " SELECT Codigo FROM CadProduto WHERE Classificacao = " + MSqlStr(TxtCodigo)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    Me.Hide
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                    Me.Show: DoEvents
                    Set TblCons = Nothing
                    TxtCodigo.SetFocus
                    Exit Sub
                Else
                    TxtCodigo = TblCons("Codigo")
                    Set TblCons = Nothing
                End If
            End If
        End If
    End If
    If Opcao = "I" Then
        If Mid(TxtCodigo, 6, 1) <> "-" And Len(TxtCodigo) <= 5 Then
            MascTip = "#####": MascCpo = Left(TxtCodigo, 5): Mascara: Codigo = MascRet
            Calcular = 0: WZA = Left(Codigo, 5)
            For AA = 1 To Len(WZA)
                Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
            Next AA
            DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
            If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
            TxtCodigo = Left(Codigo, 5) + "-" + Right(Str(Calcular), 1)
        End If
    End If
    MascTip = "#####-#": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT  Codigo,Setor,Ativo  FROM CadProduto WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProduto.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            Me.Hide
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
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
        If Opcao = "A" Then
            Ler_Tabela
            If CaminhoCliente = "SAVEG" Then
                If Opcao = "A" And TblCadProduto("Setor") <> "04" And Val(EmpresaFixa) <> 0 Then
                    Me.Hide
                    MsgBox "Somente Consulta ou pela Matriz", vbExclamation, "Atenção !!!"
                    Me.Show: DoEvents
                    TxtCodigo.SetFocus
                    Exit Sub
                End If
            End If
            If IsNull(TblCadProduto("Ativo")) Then
                Me.Hide
                MsgBox "PRODUTO DESATIVADO" + Chr(13) + Chr(13) + "FAVOR NÃO UTILIZÁ-LO", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
            End If
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True:   Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            Me.Hide
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtCodigo.SetFocus
            Exit Sub
        End If
        If Opcao = "I" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtCodigo <= "79999-9" Then
           TxtLista = "X"
        End If
    End If
1000
End Sub
Private Sub TxtAtivo_Change()
    If TxtAtivo = "X" Then
       If Left(TxtNome, 2) = "##" Then TxtNome = Mid(TxtNome, 3)
       If Left(TxtNomeComplementar, 2) = "##" Then TxtNomeComplementar = Mid(TxtNomeComplementar, 3)
    Else
       If Left(TxtNome, 2) <> "##" Then TxtNome = "##" + TxtNome
       If Left(TxtNomeComplementar, 2) <> "##" Then TxtNomeComplementar = "##" + TxtNomeComplementar
    End If
End Sub
Private Sub TxtAtivo_GotFocus()
    TxtAtivo.SelStart = 0
    TxtAtivo.SelLength = Len(TxtAtivo)
    TxtAtivo.BackColor = &H80000016
End Sub
Private Sub TxtAtivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAtivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtAtivo_DblClick: KeyAscii = 0
End Sub
Private Sub TxtAtivo_LostFocus()
    TxtAtivo.BackColor = &H80000005
End Sub
Private Sub TxtAtivo_DblClick()
    If Trim(TxtAtivo) = "" Then TxtAtivo = "X": SendKeys "{TAB}": Exit Sub
    If TxtAtivo = "X" Then TxtAtivo = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNaoComercializavel_GotFocus()
    TxtNaoComercializavel.SelStart = 0
    TxtNaoComercializavel.SelLength = Len(TxtNaoComercializavel)
    TxtNaoComercializavel.BackColor = &H80000016
End Sub
Private Sub TxtNaoComercializavel_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNaoComercializavel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtNaoComercializavel_DblClick: KeyAscii = 0
End Sub
Private Sub TxtNaoComercializavel_LostFocus()
    TxtNaoComercializavel.BackColor = &H80000005
End Sub
Private Sub TxtNaoComercializavel_DblClick()
    If Trim(TxtNaoComercializavel) = "" Then TxtNaoComercializavel = "X": SendKeys "{TAB}": Exit Sub
    If TxtNaoComercializavel = "X" Then TxtNaoComercializavel = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCadastro_GotFocus()
    If (TxtCadastro = "" Or MVal(TxtCadastro) = 0) And MVal(TxtCodigo) <> 0 Then
        TxtCadastro = CStr(TblWorkEmp("Data"))
    End If
    TxtCadastro.SelStart = 0
    TxtCadastro.SelLength = Len(TxtCadastro)
    TxtCadastro.BackColor = &H80000016
End Sub
Private Sub TxtCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TxtClasse.SetFocus
End Sub
Private Sub TxtCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtClasse.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCadastro_LostFocus()
    TxtCadastro.BackColor = &H80000005
    If Len(TxtCadastro) <> 0 Then
        Set Foco = FrmCadProduto.TxtCadastro
        MascTip = "##/##/####": MascCpo = TxtCadastro: Mascara: TxtCadastro = MascRet
    End If
End Sub
Private Sub TxtClasse_GotFocus()
    MensStatusBar "[F1]-Grid"
    If Len(TxtClasse) <> 0 Then
        MascTip = "#####": MascCpo = TxtClasse: Mascara: TxtClasse = MascRet
    End If
    TxtClasse.SelStart = 0
    TxtClasse.SelLength = Len(TxtClasse)
    TxtClasse.BackColor = &H80000016
End Sub
Private Sub TxtClasse_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClasse = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtClasse
        FrmGridCadProdutoClasse.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtClasse_KeyPress(KeyAscii As Integer)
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
Private Sub TxtClasse_LostFocus()
    TxtClasse.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtClasse) <> 0 Then
        MascTip = "#####": MascCpo = TxtClasse: Mascara: TxtClasse = MascRet
        DescricaoClasse
    End If
End Sub
Private Sub DescricaoClasse()
    If TxtClasse = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoClasse WHERE Codigo = " + AspTip + TxtClasse + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblClasseDescricao.Caption = TblCons("Nome")
        SQL = " SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblCons("TmTr"))
        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
        LblTipoClasse = "TRIBUTADOS : " + TblCons("TmTr") + "-" + TblConsTipo("Nome") + vbCrLf
        Set TblConsTipo = Nothing
        SQL = " SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblCons("TmIs"))
        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
        LblTipoClasse = LblTipoClasse + "ISENTOS    : " + TblCons("TmIs") + "-" + TblConsTipo("Nome") + vbCrLf
        Set TblConsTipo = Nothing
        SQL = " SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblCons("TmOu"))
        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
        LblTipoClasse = LblTipoClasse + "OUTROS     : " + TblCons("TmOu") + "-" + TblConsTipo("Nome")
        Set TblConsTipo = Nothing
    Else
        LblClasseDescricao.Caption = ""
        LblTipoClasse = ""
        If TxtClasse <> "" Then
            MsgBox "Classe Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtClasse = ""
            TxtClasse.SetFocus
        End If
    End If
    Set TblCons = Nothing
    SQL = " SELECT * FROM CadProdutoEspecie WHERE Codigo = " + AspTip + Left(TxtClasse, 1) + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEspecieDescricao.Caption = TblCons("Nome")
        TxtEspecie = Left(TxtClasse, 1)
    Else
        LblEspecieDescricao.Caption = ""
    End If
    Set TblCons = Nothing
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
        Set Foco = FrmCadProduto.TxtGrupo
        FrmGridCadProdutoGrupo.Show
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
    TxtGrupo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        MascTip = "#####": MascCpo = TxtGrupo: Mascara: TxtGrupo = MascRet
        DescricaoGrupo
    End If
End Sub
Private Sub DescricaoGrupo()
    If TxtGrupo = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoGrupo WHERE Codigo = " + AspTip + TxtGrupo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = TblCons("Nome")
    Else
        LblGrupoDescricao.Caption = ""
        If TxtGrupo <> "" Then
            MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 0
            TxtGrupo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEspecificacao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEspecificacao.SelStart = 0
    TxtEspecificacao.SelLength = Len(TxtEspecificacao)
    TxtEspecificacao.BackColor = &H80000016
End Sub
Private Sub TxtEspecificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEspecificacao = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtEspecificacao
        FrmGridCadProdutoEspecificacao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEspecificacao_LostFocus()
    TxtEspecificacao.BackColor = &H80000005
    If Len(TxtEspecificacao) <> 0 Then
        MascTip = "###": MascCpo = TxtEspecificacao: Mascara: TxtEspecificacao = MascRet
        DescricaoEspecificacao
    End If
    MensStatusBar ""
End Sub
Private Sub DescricaoEspecificacao()
    If TxtEspecificacao = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoEspecificacao WHERE Codigo = " + AspTip + TxtEspecificacao + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEspecificacaoDescricao.Caption = TblCons("Nome")
    Else
        LblEspecificacaoDescricao.Caption = ""
        If TxtEspecificacao <> "" Then
            MsgBox "Especificação Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtEspecificacao.SetFocus
        End If
    End If
    Set TblCons = Nothing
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
   ' KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    '*****************************************************************************************************************************
    If TxtNomeComplementar = "" Then
        TxtNomeComplementar = TxtNome
    End If
    '*****************************************************************************************************************************
    If InStr(TxtNome, "$") = 0 Then
        If TxtNome <> "" And (Opcao = "I" Or Opcao = "A") Then
            TxtNome = Dicionario("CadProduto", TxtNome, False)
        End If
    End If
    '*****************************************************************************************************************************
End Sub
Private Sub TxtReferencia_GotFocus()
    If MVal(TxtCodigo) <> 0 And TxtReferencia = "" Then TxtReferencia = "00000-0000-0000"
    TxtReferencia.SelStart = 0
    TxtReferencia.SelLength = Len(TxtReferencia)
    TxtReferencia.BackColor = &H80000016
End Sub
Private Sub TxtReferencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtReferencia = ""
        FocoPoint = True
        Set Foco = Me.TxtReferencia
        FrmGridCadProdutoReferencia.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReferencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtReferencia_LostFocus()
    TxtReferencia.BackColor = &H80000005
    If TxtReferencia <> "" Then
        DescricaoReferencia
    End If
End Sub
Private Sub DescricaoReferencia()
    If TxtReferencia = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoReferencia WHERE Codigo = " + AspTip + TxtReferencia + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblReferenciaDescricao.Caption = TblCons("Nome")
    Else
        LblReferenciaDescricao.Caption = ""
        'If TxtReferencia <> "" Then
        'MsgBox LblReferencia + " Não Cadastrado", vbExclamation, "Atenção !!!"
        'TxtReferencia.SetFocus
        'End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNomereduzido_GotFocus()
    If TxtNome <> "" And TxtNomeReduzido = "" Then
        TxtNomeReduzido = TxtNome
    End If
    TxtNomeReduzido.SelStart = 0
    TxtNomeReduzido.SelLength = Len(TxtNomeReduzido)
    TxtNomeReduzido.BackColor = &H80000016
End Sub
Private Sub TxtNomereduzido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNomereduzido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
 '   KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNomereduzido_LostFocus()
    TxtNomeReduzido.BackColor = &H80000005
    '*****************************************************************************************************************************
    If TxtNomeReduzido <> "" And (Opcao = "I" Or Opcao = "A") Then
        TxtNomeReduzido = Dicionario("CadProduto", TxtNomeReduzido, False)
    End If
    '*****************************************************************************************************************************
End Sub
Private Sub TxtNomecomplementar_GotFocus()
    If TxtNome <> "" And TxtNomeComplementar = "" Then
        TxtNomeComplementar = TxtNome
    End If
    TxtNomeComplementar.SelStart = 0
    TxtNomeComplementar.SelLength = Len(TxtNomeComplementar)
    TxtNomeComplementar.BackColor = &H80000016
End Sub
Private Sub TxtNomecomplementar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtNomecomplementar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
  '  KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNomecomplementar_LostFocus()
    TxtNomeComplementar.BackColor = &H80000005
    If InStr(TxtNomeComplementar, "$") = 0 Then
        If TxtNomeComplementar <> "" And (Opcao = "I" Or Opcao = "A") Then
            TxtNomeComplementar = Dicionario("CadProduto", TxtNomeComplementar, True)
        End If
    End If
End Sub
Private Sub TxtCapacidade_GotFocus()
    TxtCapacidade.SelStart = 0
    TxtCapacidade.SelLength = Len(TxtCapacidade)
    TxtCapacidade.BackColor = &H80000016
End Sub
Private Sub TxtCapacidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCapacidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCapacidade_LostFocus()
    TxtCapacidade.BackColor = &H80000005
    TxtCompraFator = MVal(TxtCapacidade)
    MascTip = "999999#,#####": MascCpo = TxtCompraFator: Mascara: TxtCompraFator = MascRet
End Sub
Private Sub TxtUnidade_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtUnidade.SelStart = 0
    TxtUnidade.SelLength = Len(TxtUnidade)
    TxtUnidade.BackColor = &H80000016
End Sub
Private Sub TxtUnidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtUnidade = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtUnidade
        FrmGridCadProdutoUnidade.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUnidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtUnidade_LostFocus()
    TxtUnidade.BackColor = &H80000005
    MensStatusBar ""
    DescricaoUnidade
    LblUnEtq.Caption = TxtUnidade
End Sub
Private Sub DescricaoUnidade()
    If TxtUnidade = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoUnidade WHERE Codigo = " + AspTip + TxtUnidade + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblUnConversor = TxtUnidade
        LblCustoUn = TxtUnidade
        LblUnEtq = TxtUnidade
        LblUnEstoque = TxtUnidade
        LblCustoCx = TxtConversorUnidade
        OptFrete(3).Caption = TxtUnidade
    Else
        If TxtUnidade <> "" Then
            MsgBox "Unidade Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtUnidade.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEan_GotFocus()
    If Len(TxtEan) <> 0 Then
        MascTip = "#############": MascCpo = TxtEan: Mascara: TxtEan = MascRet
    End If
    TxtEan.SelStart = 0
    TxtEan.SelLength = Len(TxtEan)
    TxtEan.BackColor = &H80000016
End Sub
Private Sub TxtEan_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "#############": MascCpo = TxtEan: Mascara: TxtEan = MascRet
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEan_LostFocus()
  TxtEan.BackColor = &H80000005
  '*********************************************************************
  If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
  '*********************************************************************
  If ProdutoAlmoxaridado = True And TxtEan = "0000000000000" Then Exit Sub
  '*********************************************************************
  If MVal(TxtEan) = 0 And MVal(TxtEan13) <> 0 Then Exit Sub
  '*********************************************************************
   If MVal(TxtEan) = 0 And ProdutoAlmoxaridado = False Then
        TxtEan = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + "0"
        TxtEan = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + MEanDac(TxtEan)
   End If
   '*********************************************************************
    AnalisarEan
   '*********************************************************************
   If Not (Left(TxtEan, 8) = "00000002" And Right(TxtEan, 1) = "0") Then
        If TxtEan < "0000000999999" Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan = "0000000000000"
            TxtEan.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
   End If
   '*********************************************************************
   If Left(TxtEan, 7) = "0000000" And MVal(TxtEan) <> 0 Then
        SQL = " SELECT Codigo FROM CodigoPadrao WHERE Codigo = " + MSqlStr(Mid(TxtEan, 8, 5) + Mid(TxtEan, 13, 1))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan = "0000000000000"
            TxtEan.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    '*********************************************************************
    If Left(TxtEan, 8) = "00000002" And Right(TxtEan, 1) = "0" Then
        SQL = " SELECT Codigo FROM CodigoPadrao WHERE Codigo = " + MSqlStr(Mid(TxtEan, 8, 5) + "-0")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan = "0000000000000"
            TxtEan.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        Set TblCons = Nothing
        '********************************************************************
        SQL = " SELECT Codigo,Nome FROM CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ( " + Chr(13)
        SQL = SQL + " Ean = " + AspTip + TxtEan + AspTip + Chr(13)
        SQL = SQL + " OR " + Chr(13)
        SQL = SQL + " Ean13 = " + AspTip + TxtEan + AspTip + Chr(13)
        SQL = SQL + " ) " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If TblCons("Codigo") <> TxtCodigo Then
                MsgBox "JÁ CADASTRADO PARA O PRODUTO" + Chr(13) + Chr(13) + TblCons("Codigo") + "-" + TblCons("Nome"), vbExclamation, "Atenção !!!"
                TxtEan.SetFocus
            End If
        End If
        Set TblCons = Nothing
        Exit Sub
    End If
    If MVal(TxtEan) = 0 And ProdutoAlmoxaridado = False Then
        TxtEan = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + "0"
        TxtEan = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + MEanDac(TxtEan)
    End If
    If Len(TxtEan) <> 0 Then
        If MVal(TxtEan) <> 0 Then
            MascTip = "#############": MascCpo = TxtEan: Mascara: TxtEan = MascRet
            Dac = MEanDac(TxtEan)
            If Dac <> Right(TxtEan, 1) Then
                MsgBox "Dac Invalido  -  [ " + Dac + " ] ", vbExclamation, "Atenção !!!"
                TxtEan.SetFocus
                Exit Sub
            End If
            SQL = " SELECT Codigo,Nome FROM CadProduto " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ( " + Chr(13)
            SQL = SQL + " Ean = " + AspTip + TxtEan + AspTip + Chr(13)
            SQL = SQL + " OR " + Chr(13)
            SQL = SQL + " Ean13 = " + AspTip + TxtEan + AspTip + Chr(13)
            SQL = SQL + " ) " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If TblCons("Codigo") <> TxtCodigo Then
                    MsgBox "JÁ CADASTRADO PARA O PRODUTO" + Chr(13) + Chr(13) + TblCons("Codigo") + "-" + TblCons("Nome"), vbExclamation, "Atenção !!!"
                    TxtEan = ""
                    TxtEan.SetFocus
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    If MVal(TxtDum14) <> 0 And MVal(TxtEan) = MVal(TxtDum14) Then
        MsgBox "O DUM14 igual ao EAN 13", vbExclamation, "Atenção !!!"
    End If
    If MVal(TxtEan) = 0 And MVal(TxtEan13) <> 0 Then
        Ean = TxtEan13
        TxtEan13 = TxtEan
        TxtEanEan = Ean
    End If
End Sub
Private Sub TxtEan13_GotFocus()
    If Len(TxtEan13) <> 0 Then
        MascTip = "#############": MascCpo = TxtEan13: Mascara: TxtEan13 = MascRet
    End If
    TxtEan13.SelStart = 0
    TxtEan13.SelLength = Len(TxtEan13)
    TxtEan13.BackColor = &H80000016
End Sub
Private Sub TxtEan13_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEan13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "#############": MascCpo = TxtEan13: Mascara: TxtEan13 = MascRet
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEan13_LostFocus()
  TxtEan13.BackColor = &H80000005
  '*********************************************************************
  If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
  '*********************************************************************
  If ProdutoAlmoxaridado = True And TxtEan13 = "0000000000000" Then Exit Sub
  '*********************************************************************
  If TxtEan13 = "0000000000000" And TxtEan <> "0000000000000" Then Exit Sub
  '*********************************************************************
   If MVal(TxtEan13) = 0 And ProdutoAlmoxaridado = False Then
        TxtEan13 = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + "0"
        TxtEan13 = "999000" + Mid(TxtCodigo, 1, 5) + Mid(TxtCodigo, 7, 1) + MEanDac(TxtEan13)
   End If
   '*********************************************************************
   AnalisarEan
   '*********************************************************************
   If Not (Left(TxtEan13, 8) = "00000002" And Right(TxtEan13, 1) = "0") Then
        If TxtEan13 < "0000000999999" Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan13 = "0000000000000"
            TxtEan13.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
   End If
   '*********************************************************************
   If Left(TxtEan13, 7) = "0000000" And MVal(TxtEan13) <> 0 Then
        SQL = " SELECT Codigo FROM CodigoPadrao WHERE Codigo = " + MSqlStr(Mid(TxtEan13, 8, 5) + Mid(TxtEan13, 13, 1))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan13.SetFocus
            TxtEan13 = "0000000000000"
            Set TblCons = Nothing
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    '*********************************************************************
    If Left(TxtEan13, 8) = "00000002" And Right(TxtEan13, 1) = "0" Then
        SQL = " SELECT Codigo FROM CodigoPadrao WHERE Codigo = " + MSqlStr(Mid(TxtEan13, 8, 5) + "-0")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Este Código não poderá ser Cadastrado como EAN", vbExclamation, "Atenção !!!"
            TxtEan13 = "0000000000000"
            TxtEan13.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        Set TblCons = Nothing
        '********************************************************************
        SQL = " SELECT Codigo,Nome FROM CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ( " + Chr(13)
        SQL = SQL + " Ean = " + AspTip + TxtEan13 + AspTip + Chr(13)
        SQL = SQL + " OR " + Chr(13)
        SQL = SQL + " Ean13 = " + AspTip + TxtEan13 + AspTip + Chr(13)
        SQL = SQL + " ) " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If TblCons("Codigo") <> TxtCodigo Then
                MsgBox "JÁ CADASTRADO PARA O PRODUTO" + Chr(13) + Chr(13) + TblCons("Codigo") + "-" + TblCons("Nome"), vbExclamation, "Atenção !!!"
                TxtEan.SetFocus
            End If
        End If
        Set TblCons = Nothing
        Exit Sub
    End If
    If Len(TxtEan13) <> 0 Then
        If MVal(TxtEan13) <> 0 Then
            MascTip = "#############": MascCpo = TxtEan13: Mascara: TxtEan13 = MascRet
            Dac = MEanDac(TxtEan13)
            If Dac <> Right(TxtEan13, 1) Then
                MsgBox "Dac Invalido  -  [ " + Dac + " ] ", vbExclamation, "Atenção !!!"
                TxtEan13.SetFocus
                Exit Sub
            End If
            SQL = " SELECT Codigo,Nome FROM CadProduto " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ( " + Chr(13)
            SQL = SQL + " Ean = " + AspTip + TxtEan13 + AspTip + Chr(13)
            SQL = SQL + " OR " + Chr(13)
            SQL = SQL + " Ean13 = " + AspTip + TxtEan13 + AspTip + Chr(13)
            SQL = SQL + " ) " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If TblCons("Codigo") <> TxtCodigo Then
                    MsgBox "JÁ CADASTRADO PARA O PRODUTO" + Chr(13) + Chr(13) + TblCons("Codigo") + "-" + TblCons("Nome"), vbExclamation, "Atenção !!!"
                    TxtEan13.SetFocus
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    If MVal(TxtEan13) <> 0 Then
        If TxtEan13 = TxtEan Then
            MsgBox "O 2o.Ean igual ao 1o.", vbExclamation, "Atenção !!!"
            TxtEan13.SetFocus
            Exit Sub
        End If
    End If
    If MVal(TxtDum14) <> 0 And MVal(TxtEan13) = MVal(TxtDum14) Then
        MsgBox "O DUM14 é igual ao EAN 13", vbExclamation, "Atenção !!!"
    End If
    If MVal(TxtEan) = 0 And MVal(TxtEan13) <> 0 Then
        Ean = TxtEan13
        TxtEan13 = TxtEan
        TxtEanEan = Ean
    End If
End Sub
Private Sub AnalisarEan()
    If TxtDum14 = "0" + TxtEan Or TxtDum14 = "0" + TxtEan13 Then
       TxtDum14 = "00000000000000"
    End If
    If Left(TxtEan, 3) = "999" And Left(TxtEan13, 3) <> "000" Then
        Ean = "0000000000000"
        Ean13 = TxtEan13
        TxtEan = Ean13
        TxtEan13 = Ean
    End If
    If Left(TxtEan, 3) <> "000" And Left(TxtEan13, 3) = "999" Then
        Ean = TxtEan
        Ean13 = "0000000000000"
        TxtEan = Ean
        TxtEan13 = Ean13
    End If
End Sub
Private Sub TxtDum14_GotFocus()
    TxtDum14.BackColor = &H80000016
    If Len(TxtDum14) <> 0 Then
        MascTip = "##############": MascCpo = TxtDum14: Mascara: TxtDum14 = MascRet
    End If
    TxtDum14.SelStart = 0
    TxtDum14.SelLength = Len(TxtDum14)
End Sub
Private Sub TxtDum14_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDum14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "##############": MascCpo = TxtDum14: Mascara: TxtDum14 = MascRet
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtDum14_LostFocus()
    '*********************************************************************
    AnalisarEan
    '*********************************************************************
    TxtDum14.BackColor = &H80000005
    If Len(TxtDum14) <> 0 Then
        MascTip = "##############": MascCpo = TxtDum14: Mascara: TxtDum14 = MascRet
    End If
End Sub
Private Sub TxtVinculo_GotFocus()
    If TxtVinculo = "" And MVal(TxtCodigo) <> 0 Then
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
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": ListaAssociadoOk = False
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": ListaAssociadoOk = False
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
        MascTip = "#####": MascCpo = Left(TxtVinculo, 5): Mascara: TxtVinculo = MascRet
        MCalcDacVinculo
    End If
    If TxtVinculo <> TxtCodigo Or Opcao = "A" Then
        DescricaoVinculo
    Else
        LblVinculoDescricao.Caption = TxtNome
    End If
    TxtVinculo.BackColor = &H80000005
End Sub
Private Sub DescricaoVinculo()
    If TxtVinculo = "" Then Exit Sub
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblVinculoDescricao.Caption = TblCons("Nome")
    Else
        LblVinculoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtVinculo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TabNavegacao.Tab = 0
                TxtVinculo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPesoliquido_GotFocus()
    TxtPesoLiquido.SelStart = 0
    TxtPesoLiquido.SelLength = Len(TxtPesoLiquido)
    TxtPesoLiquido.BackColor = &H80000016
End Sub
Private Sub TxtPesoliquido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPesoliquido_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPesoliquido_LostFocus()
    TxtPesoLiquido.BackColor = &H80000005
    If Len(TxtPesoLiquido) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtPesoLiquido: Mascara: TxtPesoLiquido = MascRet
    End If
End Sub
Private Sub TxtPesobruto_GotFocus()
    TxtPesoBruto.SelStart = 0
    TxtPesoBruto.SelLength = Len(TxtPesoBruto)
    TxtPesoBruto.BackColor = &H80000016
End Sub
Private Sub TxtPesobruto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPesobruto_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPesobruto_LostFocus()
    TxtPesoBruto.BackColor = &H80000005
    If Len(TxtPesoBruto) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtPesoBruto: Mascara: TxtPesoBruto = MascRet
    End If
End Sub
Private Sub TxtArmazenagem_GotFocus()
    TxtArmazenagem.SelStart = 0
    TxtArmazenagem.SelLength = Len(TxtArmazenagem)
    TxtArmazenagem.BackColor = &H80000016
End Sub
Private Sub TxtArmazenagem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArmazenagem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArmazenagem_LostFocus()
    TxtArmazenagem.BackColor = &H80000005
End Sub
Private Sub TxtMinimo_GotFocus()
    TxtMinimo.SelStart = 0
    TxtMinimo.SelLength = Len(TxtMinimo)
    TxtMinimo.BackColor = &H80000016
End Sub
Private Sub TxtMinimo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMinimo_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtMinimo_LostFocus()
    TxtMinimo.BackColor = &H80000005
    If Len(TxtMinimo) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtMinimo: Mascara: TxtMinimo = MascRet
    End If
End Sub
Private Sub TxtMaximo_GotFocus()
    TxtMaximo.SelStart = 0
    TxtMaximo.SelLength = Len(TxtMaximo)
    TxtMaximo.BackColor = &H80000016
End Sub
Private Sub TxtMaximo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMaximo_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtMaximo_LostFocus()
    TxtMaximo.BackColor = &H80000005
    If Len(TxtMaximo) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtMaximo: Mascara: TxtMaximo = MascRet
    End If
End Sub
Private Sub TxtPlanilha_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPlanilha.SelStart = 0
    TxtPlanilha.SelLength = Len(TxtPlanilha)
    TxtPlanilha.BackColor = &H80000016
End Sub
Private Sub TxtPlanilha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPlanilha = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtPlanilha
        FrmGridPcpPlanilha.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPlanilha_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPlanilha_LostFocus()
    TxtPlanilha.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPlanilha) <> 0 Then
        MascTip = "####": MascCpo = TxtPlanilha: Mascara: TxtPlanilha = MascRet
    End If
    DescricaoPlanilha
End Sub
Private Sub DescricaoPlanilha()
    If TxtPlanilha = "" Then
       TxtPlanilha = "0000"
       Exit Sub
    End If
    SQL = " SELECT * FROM PcpPlanilha WHERE Codigo = " + MSqlStr(TxtPlanilha)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPlanilhaDescricao.Caption = TblCons("Nome")
    Else
        LblPlanilhaDescricao.Caption = ""
        If TxtPlanilha <> "" Then
            MsgBox "Planilha Não Cadastrada", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 1
            TxtPlanilha.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEtiquetaqtd_GotFocus()
    TxtEtiquetaQtd.SelStart = 0
    TxtEtiquetaQtd.SelLength = Len(TxtEtiquetaQtd)
    TxtEtiquetaQtd.BackColor = &H80000016
End Sub
Private Sub TxtEtiquetaqtd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEtiquetaqtd_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEtiquetaqtd_LostFocus()
    TxtEtiquetaQtd.BackColor = &H80000005
    If Len(TxtEtiquetaQtd) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtEtiquetaQtd: Mascara: TxtEtiquetaQtd = MascRet
    End If
End Sub
Private Sub TxtEtiquetatipo_GotFocus()
    If Opcao = "I" And TxtEtiquetaTipo = "" Then TxtEtiquetaTipo = "I"
    TxtEtiquetaTipo.SelStart = 0
    TxtEtiquetaTipo.SelLength = Len(TxtEtiquetaTipo)
    TxtEtiquetaTipo.BackColor = &H80000016
End Sub
Private Sub TxtEtiquetatipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtEtiquetatipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEtiquetatipo_LostFocus()
    If TxtEtiquetaTipo <> "" Then
        If Not (TxtEtiquetaTipo = "I" Or TxtEtiquetaTipo = "V" Or TxtEtiquetaTipo = "T") Then
            TxtEtiquetaTipo.SetFocus
        End If
    End If
    TxtEtiquetaTipo.BackColor = &H80000005
End Sub
Private Sub TxtCompraFator_GotFocus()
    If MVal(TxtCodigo) <> 0 And MVal(TxtCompraFator) = 0 Then TxtCompraFator = "1"
    TxtCompraFator.SelStart = 0
    TxtCompraFator.SelLength = Len(TxtCompraFator)
    TxtCompraFator.BackColor = &H80000016
End Sub
Private Sub TxtCompraFator_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCompraFator_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCompraFator_LostFocus()
    TxtCompraFator.BackColor = &H80000005
    If Len(TxtCompraFator) <> 0 Then
        MascTip = "999999#,#####": MascCpo = TxtCompraFator: Mascara: TxtCompraFator = MascRet
    End If
End Sub
Private Sub TxtConversorFator_GotFocus()
    If MVal(TxtCodigo) <> 0 And MVal(TxtConversorFator) = 0 Then TxtConversorFator = "1"
    TxtConversorFator.SelStart = 0
    TxtConversorFator.SelLength = Len(TxtConversorFator)
    TxtConversorFator.BackColor = &H80000016
End Sub
Private Sub TxtConversorFator_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConversorFator_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtConversorFator_LostFocus()
    TxtConversorFator.BackColor = &H80000005
    If Len(TxtConversorFator) <> 0 Then
        MascTip = "999999#,#####": MascCpo = TxtConversorFator: Mascara: TxtConversorFator = MascRet
    End If
End Sub
Private Sub TxtConversorunidade_GotFocus()
    If TxtConversorUnidade = "" And MVal(TxtConversorFator) = 1 Then
        TxtConversorUnidade = TxtUnidade
    End If
    MensStatusBar "[F1]-Grid"
    TxtConversorUnidade.SelStart = 0
    TxtConversorUnidade.SelLength = Len(TxtConversorUnidade)
    TxtConversorUnidade.BackColor = &H80000016
End Sub
Private Sub TxtConversorunidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConversorUnidade = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtConversorUnidade
        FrmGridCadProdutoUnidade.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConversorunidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtConversorunidade_LostFocus()
    If TxtConversorUnidade <> "" Then
        If TxtConversorUnidade = TxtUnidade Then
            MascTip = "999999#,#####": MascCpo = "1": Mascara: TxtConversorFator = MascRet
        End If
    End If
    TxtConversorUnidade.BackColor = &H80000005
    MensStatusBar ""
    DescricaoConversorUnidade
End Sub
Private Sub DescricaoConversorUnidade()
    If TxtConversorUnidade = "" Then Exit Sub
    SQL = " SELECT * FROM CadProdutoUnidade WHERE Codigo = " + AspTip + TxtConversorUnidade + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCustoCx.Caption = TxtConversorUnidade
    Else
        If TxtConversorUnidade <> "" Then
            MsgBox "Unidade Não Cadastrada", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 1
            TxtConversorUnidade.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVolume_GotFocus()
    If MVal(TxtCodigo) <> 0 And MVal(TxtVolume) = 0 Then TxtVolume = "1"
    TxtVolume.SelStart = 0
    TxtVolume.SelLength = Len(TxtVolume)
    TxtVolume.BackColor = &H80000016
End Sub
Private Sub TxtVolume_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVolume_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtVolume_LostFocus()
    TxtVolume.BackColor = &H80000005
    If Len(TxtVolume) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtVolume: Mascara: TxtVolume = MascRet
    End If
End Sub
Private Sub TxtCompraMinima_GotFocus()
    TxtCompraMinima.SelStart = 0
    TxtCompraMinima.SelLength = Len(TxtCompraMinima)
    TxtCompraMinima.BackColor = &H80000016
End Sub
Private Sub TxtCompraMinima_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCompraMinima_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCompraMinima_LostFocus()
    TxtCompraMinima.BackColor = &H80000005
    If Len(TxtCompraMinima) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtCompraMinima: Mascara: TxtCompraMinima = MascRet
        If Val(Replace(TxtCompraMinima, ",", ".")) = 0 Then
            TxtCompraMinima = "1,000"
            TabNavegacao.Tab = 2
            TxtCompraMinima.SetFocus
        End If
    End If
End Sub
Private Sub TxtDescAtacado_GotFocus()
    TxtDescAtacado.SelStart = 0
    TxtDescAtacado.SelLength = Len(TxtDescAtacado)
    TxtDescAtacado.BackColor = &H80000016
End Sub
Private Sub TxtDescAtacado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescAtacado_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDescAtacado_LostFocus()
    TxtDescAtacado.BackColor = &H80000005
    If Len(TxtDescAtacado) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtDescAtacado: Mascara: TxtDescAtacado = MascRet
    End If
End Sub
Private Sub TxtCompraFilial_DblClick()
    If Trim(TxtCompraFilial) = "" Then TxtCompraFilial = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCompraFilial) = "X" Then TxtCompraFilial = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCompraFilial_GotFocus()
    TxtCompraFilial.SelStart = 0
    TxtCompraFilial.SelLength = Len(TxtCompraFilial)
    TxtCompraFilial.BackColor = &H80000016
End Sub
Private Sub TxtCompraFilial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCompraFilial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCompraFilial_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCompraFilial_LostFocus()
    TxtCompraFilial.BackColor = &H80000005
End Sub
Private Sub TxtRecebeDevolve_DblClick()
    If Trim(TxtRecebeDevolve) = "" Then TxtRecebeDevolve = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtRecebeDevolve) = "X" Then TxtRecebeDevolve = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtRecebeDevolve_GotFocus()
    TxtRecebeDevolve.SelStart = 0
    TxtRecebeDevolve.SelLength = Len(TxtRecebeDevolve)
    TxtRecebeDevolve.BackColor = &H80000016
End Sub
Private Sub TxtRecebeDevolve_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRecebeDevolve_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtRecebeDevolve_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecebeDevolve_LostFocus()
    TxtRecebeDevolve.BackColor = &H80000005
End Sub
Private Sub TxtMinMaxCalc_DblClick()
    If Trim(TxtMinMaxCalc) = "" Then TxtMinMaxCalc = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtMinMaxCalc) = "X" Then TxtMinMaxCalc = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtMinMaxCalc_GotFocus()
    TxtMinMaxCalc.SelStart = 0
    TxtMinMaxCalc.SelLength = Len(TxtMinMaxCalc)
    TxtMinMaxCalc.BackColor = &H80000016
End Sub
Private Sub TxtMinMaxCalc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMinMaxCalc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtMinMaxCalc_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMinMaxCalc_LostFocus()
    TxtMinMaxCalc.BackColor = &H80000005
End Sub
Private Sub TxtCompraseguranca_GotFocus()
    TxtCompraSeguranca.SelStart = 0
    TxtCompraSeguranca.SelLength = Len(TxtCompraSeguranca)
    TxtCompraSeguranca.BackColor = &H80000016
End Sub
Private Sub TxtCompraseguranca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCompraseguranca_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCompraseguranca_LostFocus()
    TxtCompraSeguranca.BackColor = &H80000005
    If Len(TxtCompraSeguranca) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtCompraSeguranca: Mascara: TxtCompraSeguranca = MascRet
    End If
End Sub
Private Sub TxtCompraTmpRep_GotFocus()
    TxtCompraTmpRep.SelStart = 0
    TxtCompraTmpRep.SelLength = Len(TxtCompraTmpRep)
    TxtCompraTmpRep.BackColor = &H80000016
End Sub
Private Sub TxtCompraTmpRep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCompraTmpRep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCompraTmpRep_LostFocus()
    TxtCompraTmpRep.BackColor = &H80000005
    If Len(TxtCompraTmpRep) <> 0 Then
        MascTip = "99999#": MascCpo = TxtCompraTmpRep: Mascara: TxtCompraTmpRep = MascRet
    End If
End Sub
Private Sub TxtGiro_GotFocus()
    TxtGiro.SelStart = 0
    TxtGiro.SelLength = Len(TxtGiro)
    TxtGiro.BackColor = &H80000016
End Sub
Private Sub TxtGiro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGiro_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGiro_LostFocus()
    TxtGiro.BackColor = &H80000005
    If Len(TxtGiro) <> 0 Then
        MascTip = "999#": MascCpo = TxtGiro: Mascara: TxtGiro = MascRet
    End If
End Sub
Private Sub TxtAssociado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssociado.SelStart = 0
    TxtAssociado.SelLength = Len(TxtAssociado)
    TxtAssociado.BackColor = &H80000016
End Sub
Private Sub TxtAssociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssociado = ""
        FocoPoint = True
        Set Foco = Me.TxtAssociado
        FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssociado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAssociado_LostFocus()
    MensStatusBar ""
    TxtAssociado.BackColor = &H80000005
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
End Sub
Private Sub DescricaoAssociado()
    If TxtAssociado = "" Then Exit Sub
    SQL = " SELECT * FROM CadAssociado WHERE Codigo = " + AspTip + TxtAssociado + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
    Else
        LblAssociadoDescricao.Caption = ""
        If TxtAssociado <> "" Then
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 2
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
'***************************************************************************************************
'*********************************** DECRETO *******************************************************
'***************************************************************************************************
Private Sub TxtDecreto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDecreto.SelStart = 0
    TxtDecreto.SelLength = Len(TxtDecreto)
    TxtDecreto.BackColor = &H80000016
End Sub
Private Sub TxtDecreto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDecreto = ""
        FocoCmbPoint = True
        Set FocoCmb = Me.TxtDecreto
        If Servico = False Then
           FrmGridLivDepartamentoCod.Show
        Else
           FrmGridLivDepartamentoServCod.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDecreto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then
        For A = 0 To TxtDecreto.ListCount - 1
           If TxtDecreto.List(A) = TxtDecreto Then
              TxtDecreto.RemoveItem (A)
              Exit For
           End If
        Next A
        KeyAscii = 0
        DescricaoDecreto
        TxtDecreto.SelStart = 0
        TxtDecreto.SelLength = Len(TxtDecreto)
        Exit Sub
    End If
End Sub
Private Sub TxtDecreto_LostFocus()
    MensStatusBar ""
    TxtDecreto.BackColor = &H80000005
    DescricaoDecreto
End Sub
Private Sub DescricaoDecreto()
    If TxtCodigo = "" Then Exit Sub
    If FocoCmbPoint = True Then Exit Sub
    If TxtDecreto = "" Then GoTo 1000
    If Len(Trim(MRight(TxtDecreto, " "))) >= 6 Then
       TxtDecreto = MFormat(TxtDecreto, "{#### ##/##/####}")
    Else
        TxtDecreto = MFormat(TxtDecreto, "####") + " " + MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    Decreto = MFormat(MLeft(TxtDecreto, " "), "####")
    If Len(Trim(MRight(TxtDecreto, " "))) >= 6 Then
        Data = MFormat(MRight(TxtDecreto, " "), "##/##/####")
    Else
        Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    If IsDate(Data) = False Then Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    '***************************************************************************************************
    TxtDecreto.AddItem (Decreto + " " + Data)
    '***************************************************************************************************
1000
    If TxtDecreto = "" And TxtDecreto.ListCount = 0 Then Exit Sub
    If TxtDecreto.ListCount = 0 Then GoTo 2000
    Dim CpoTmp(9999)
    Max = TxtDecreto.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = TxtDecreto.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
                Tr = CpoTmp(AA)
                CpoTmp(AA) = CpoTmp(BB)
                CpoTmp(BB) = Tr
            End If
        Next BB
    Next AA
    TxtDecreto.Clear
    If Max < 0 Then GoTo 2000
    TxtDecreto.AddItem (CpoTmp(0))
    TxtDecreto = CpoTmp(Max)
    For A = 1 To Max
        If Right(CpoTmp(A - 1), 10) <> Right(CpoTmp(A), 10) Then
           TxtDecreto.AddItem (CpoTmp(A))
           If CDate(Right(CpoTmp(Max - A), 10)) <= Date Then
              TxtDecreto = CpoTmp(Max - A)
           End If
        End If
    Next A
2000
    '***************************************************************************************************
    TxtDecreto = MFormat(TxtDecreto, "{#### ##/##/####}")
    Decreto = MFormat(MLeft(TxtDecreto, " "), "####")
    '***************************************************************************************************
    If Servico = False Then
       SQL = " SELECT * FROM LivDepartamento WHERE Departamento = " + AspTip + Decreto + AspTip
    Else
       SQL = " SELECT * FROM LivDepartamentoServ WHERE Departamento = " + AspTip + Decreto + AspTip
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDecretoDescricao = Trim(TblCons("Descricao"))
    Else
        LblDecretoDescricao = ""
        If TxtDecreto <> "" Then
            If Servico = False Then
               MsgBox "Decreto Não Cadastrado", vbExclamation, "Atenção !!!"
            Else
               MsgBox "Decreto Não Cadastrado como Serviço", vbExclamation, "Atenção !!!"
            End If
            TabNavegacao.Tab = 3
            TxtDecreto = ""
            TxtDecreto.SetFocus
        End If
    End If
    Set TblCons = Nothing
    '***************************************************************************************************
End Sub
'***************************************************************************************************
'*********************************** DEPARTAMENTO **************************************************
'***************************************************************************************************
Private Sub TxtDepartamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDepartamento.SelStart = 0
    TxtDepartamento.SelLength = Len(TxtDepartamento)
    TxtDepartamento.BackColor = &H80000016
End Sub
Private Sub TxtDepartamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDepartamento = ""
        FocoCmbPoint = True
        Set FocoCmb = Me.TxtDepartamento
        FrmGridCadProdutoDepartamento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDepartamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":  Exit Sub
    If KeyAscii = Asc("-") Then
        For A = 0 To TxtDepartamento.ListCount - 1
           If TxtDepartamento.List(A) = TxtDepartamento Then
              TxtDepartamento.RemoveItem (A)
              Exit For
           End If
        Next A
        KeyAscii = 0
        DescricaoDepartamento
        TxtDepartamento.SelStart = 0
        TxtDepartamento.SelLength = Len(TxtDepartamento)
        Exit Sub
    End If
End Sub
Private Sub TxtDepartamento_LostFocus()
    MensStatusBar ""
    TxtDepartamento.BackColor = &H80000005
    DescricaoDepartamento
End Sub
Private Sub DescricaoDepartamento()
    If TxtCodigo = "" Then Exit Sub
    If FocoCmbPoint = True Then Exit Sub
    If TxtDepartamento = "" Then GoTo 1000
    If Len(Trim(MRight(TxtDepartamento, " "))) >= 4 Then
       TxtDepartamento = MFormat(TxtDepartamento, "{## ##/##/####}")
    Else
        TxtDepartamento = MFormat(TxtDepartamento, "##") + " " + MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    Departamento = MFormat(MLeft(TxtDepartamento, " "), "##")
    If Len(Trim(MRight(TxtDepartamento, " "))) >= 4 Then
        Data = MFormat(MRight(TxtDepartamento, " "), "##/##/####")
    Else
        Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    If IsDate(Data) = False Then Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    '***************************************************************************************************
    TxtDepartamento.AddItem (Departamento + " " + Data)
    '***************************************************************************************************
1000
    If TxtDepartamento = "" And TxtDepartamento.ListCount = 0 Then Exit Sub
    If TxtDepartamento.ListCount = 0 Then GoTo 2000
    Dim CpoTmp(9999)
    Max = TxtDepartamento.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = TxtDepartamento.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
                Tr = CpoTmp(AA)
                CpoTmp(AA) = CpoTmp(BB)
                CpoTmp(BB) = Tr
            End If
        Next BB
    Next AA
    TxtDepartamento.Clear
    If Max < 0 Then GoTo 2000
    TxtDepartamento.AddItem (CpoTmp(0))
    TxtDepartamento = CpoTmp(Max)
    For A = 1 To Max
        If Right(CpoTmp(A - 1), 10) <> Right(CpoTmp(A), 10) Then
           TxtDepartamento.AddItem (CpoTmp(A))
           If CDate(Right(CpoTmp(Max - A), 10)) <= Date Then
              TxtDepartamento = CpoTmp(Max - A)
           End If
        End If
    Next A
2000
    '***************************************************************************************************
    TxtDepartamento = MFormat(TxtDepartamento, "{## ##/##/####}")
    Departamento = MFormat(MLeft(TxtDepartamento, " "), "##")
    '***************************************************************************************************
    SQL = " SELECT * FROM CadProdutoDepartamento WHERE Codigo = " + AspTip + Departamento + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDepartamentoDescricao = Trim(TblCons("Descricao"))
    Else
        LblDepartamentoDescricao = ""
        If TxtDepartamento <> "" Then
            MsgBox "Departamento Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 3
            TxtDepartamento = ""
            TxtDepartamento.SetFocus
        End If
    End If
    Set TblCons = Nothing
    '***************************************************************************************************
End Sub
'***************************************************************************************************
'*********************************** SITUACAO ******************************************************
'***************************************************************************************************
Private Sub TxtSituacao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSituacao.SelStart = 0
    TxtSituacao.SelLength = Len(TxtSituacao)
    TxtSituacao.BackColor = &H80000016
End Sub
Private Sub TxtSituacao_KeyDown(KeyCode As Integer, Shift As Integer)
     If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSituacao = ""
        FocoCmbPoint = True
        Set FocoCmb = Me.TxtSituacao
        FrmGridLivSTributaria.Show
    End If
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then
        For A = 0 To TxtSituacao.ListCount - 1
           If TxtSituacao.List(A) = TxtSituacao Then
              TxtSituacao.RemoveItem (A)
              Exit For
           End If
        Next A
        KeyAscii = 0
        DescricaoSituacao
        TxtSituacao.SelStart = 0
        TxtSituacao.SelLength = Len(TxtSituacao)
        Exit Sub
    End If
End Sub
Private Sub TxtSituacao_LostFocus()
    MensStatusBar ""
    TxtSituacao.BackColor = &H80000005
    DescricaoSituacao
End Sub
Private Sub DescricaoSituacao()
    If TxtCodigo = "" Then Exit Sub
    If FocoCmbPoint = True Then Exit Sub
    If TxtSituacao = "" Then GoTo 1000
    If Len(Trim(MRight(TxtSituacao, " "))) >= 5 Then
       TxtSituacao = MFormat(TxtSituacao, "{### ##/##/####}")
    Else
        TxtSituacao = MFormat(TxtSituacao, "###") + " " + MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    Situacao = MFormat(MLeft(TxtSituacao, " "), "###")
    If Len(Trim(MRight(TxtSituacao, " "))) >= 5 Then
        Data = MFormat(MRight(TxtSituacao, " "), "##/##/####")
    Else
        Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    If IsDate(Data) = False Then Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    '***************************************************************************************************
    TxtSituacao.AddItem (Situacao + " " + Data)
    '***************************************************************************************************
1000
    If TxtSituacao = "" And TxtSituacao.ListCount = 0 Then Exit Sub
    If TxtSituacao.ListCount = 0 Then GoTo 2000
    Dim CpoTmp(9999)
    Max = TxtSituacao.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = TxtSituacao.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
                Tr = CpoTmp(AA)
                CpoTmp(AA) = CpoTmp(BB)
                CpoTmp(BB) = Tr
            End If
        Next BB
    Next AA
    TxtSituacao.Clear
    If Max < 0 Then GoTo 2000
    TxtSituacao.AddItem (CpoTmp(0))
    TxtSituacao = CpoTmp(Max)
    For A = 1 To Max
        If Right(CpoTmp(A - 1), 10) <> Right(CpoTmp(A), 10) Then
           TxtSituacao.AddItem (CpoTmp(A))
           If CDate(Right(CpoTmp(Max - A), 10)) <= Date Then
              TxtSituacao = CpoTmp(Max - A)
           End If
        End If
    Next A
2000
    '***************************************************************************************************
    TxtSituacao = MFormat(TxtSituacao, "{### ##/##/####}")
    Situacao = MFormat(MLeft(TxtSituacao, " "), "###")
    '***************************************************************************************************
    SQL = " SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblSituacaoDescricao = TblCons("Descricao") + "  [" + TblCons("Tipo") + "]"
        If ((TblCons("Tipo") = "ST" Or TblCons("Tipo") = "TS") And EmpresaUF = "SP") Or ChkIvaPvv.Value = 1 Then
            TxtCf.Visible = True
            ListaPVV.Visible = True
            LblListaPvv.Visible = True
            CmdListaPvv.Visible = True
            If LogPauta = "X" Then
                ListaPauta.Visible = True
                LblListaPauta.Visible = True
                CmdListaPauta.Visible = True
                TxtPautaUF.Visible = True
            Else
                ListaPauta.Visible = False
                LblListaPauta.Visible = False
                CmdListaPauta.Visible = False
                TxtPautaUF.Visible = False
            End If
        Else
            TxtCf.Visible = False
            ListaPVV.Visible = False
            LblListaPvv.Visible = False
            CmdListaPvv.Visible = False
            TxtCf.Visible = False
            ListaPauta.Visible = False
            LblListaPauta.Visible = False
            CmdListaPauta.Visible = False
            TxtPautaUF.Visible = False
        End If
    Else
        LblSituacaoDescricao = ""
        If TxtSituacao <> "" Then
            MsgBox "Situacao Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 3
            TxtSituacao = ""
            TxtSituacao.SetFocus
        End If
    End If
    Set TblCons = Nothing
    '***************************************************************************************************
End Sub
'***************************************************************************************************
'*********************************** SITUACAOFE ****************************************************
'***************************************************************************************************
Private Sub TxtSituacaoFE_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSituacaoFE.SelStart = 0
    TxtSituacaoFE.SelLength = Len(TxtSituacaoFE)
    TxtSituacaoFE.BackColor = &H80000016
End Sub
Private Sub TxtSituacaoFE_KeyDown(KeyCode As Integer, Shift As Integer)
     If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSituacaoFE = ""
        FocoCmbPoint = True
        Set FocoCmb = Me.TxtSituacaoFE
        FrmGridLivSTributaria.Show
    End If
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":  Exit Sub
    If KeyAscii = Asc("-") Then
        For A = 0 To TxtSituacaoFE.ListCount - 1
           If TxtSituacaoFE.List(A) = TxtSituacaoFE Then
              TxtSituacaoFE.RemoveItem (A)
              Exit For
           End If
        Next A
        KeyAscii = 0
        DescricaoSituacaoFE
        TxtSituacaoFE.SelStart = 0
        TxtSituacaoFE.SelLength = Len(TxtSituacaoFE)
        Exit Sub
    End If
End Sub
Private Sub TxtSituacaoFE_LostFocus()
    MensStatusBar ""
    TxtSituacaoFE.BackColor = &H80000005
    DescricaoSituacaoFE
End Sub
Private Sub DescricaoSituacaoFE()
    If TxtCodigo = "" Then Exit Sub
    If FocoCmbPoint = True Then Exit Sub
    If TxtSituacaoFE = "" Then GoTo 1000
    If Len(Trim(MRight(TxtSituacaoFE, " "))) >= 5 Then
       TxtSituacaoFE = MFormat(TxtSituacaoFE, "{### ##/##/####}")
    Else
        TxtSituacaoFE = MFormat(TxtSituacaoFE, "###") + " " + MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    SituacaoFe = MFormat(MLeft(TxtSituacaoFE, " "), "###")
    If Len(Trim(MRight(TxtSituacaoFE, " "))) >= 5 Then
        Data = MFormat(MRight(TxtSituacaoFE, " "), "##/##/####")
    Else
        Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    End If
    If IsDate(Data) = False Then Data = MFormat(TblWorkEmp("Data"), "##/##/####")
    '***************************************************************************************************
    TxtSituacaoFE.AddItem (SituacaoFe + " " + Data)
    '***************************************************************************************************
1000
    If TxtSituacaoFE = "" And TxtSituacaoFE.ListCount = 0 Then Exit Sub
    If TxtSituacaoFE.ListCount = 0 Then GoTo 2000
    Dim CpoTmp(9999)
    Max = TxtSituacaoFE.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = TxtSituacaoFE.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
                Tr = CpoTmp(AA)
                CpoTmp(AA) = CpoTmp(BB)
                CpoTmp(BB) = Tr
            End If
        Next BB
    Next AA
    TxtSituacaoFE.Clear
    If Max < 0 Then GoTo 2000
    TxtSituacaoFE.AddItem (CpoTmp(0))
    TxtSituacaoFE = CpoTmp(Max)
    For A = 1 To Max
        If Right(CpoTmp(A - 1), 10) <> Right(CpoTmp(A), 10) Then
           TxtSituacaoFE.AddItem (CpoTmp(A))
           If CDate(Right(CpoTmp(Max - A), 10)) <= Date Then
              TxtSituacaoFE = CpoTmp(Max - A)
           End If
        End If
    Next A
2000
    '***************************************************************************************************
    TxtSituacaoFE = MFormat(TxtSituacaoFE, "{### ##/##/####}")
    SituacaoFe = MFormat(MLeft(TxtSituacaoFE, " "), "###")
    '***************************************************************************************************
    SQL = " SELECT * FROM LivSTributaria WHERE Codigo = " + AspTip + SituacaoFe + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblSituacaoFEDescricao = TblCons("Descricao") + "  [" + TblCons("Tipo") + "]"
     Else
        LblSituacaoFEDescricao = ""
        If TxtSituacaoFE <> "" Then
            MsgBox "SituacaoFE Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 3
            TxtSituacaoFE = ""
            TxtSituacaoFE.SetFocus
        End If
    End If
    Set TblCons = Nothing
    '***************************************************************************************************
End Sub
'*******************************************************************************************************
'*******************************************************************************************************
'*******************************************************************************************************
Private Sub ChkIvaPvv_Click()
    DescricaoSituacao
End Sub
'*******************************************************************************************************
'*******************************************************************************************************
'*******************************************************************************************************
Private Sub ListaPvv_Click()
    ListaPVV.SelStart = 0
    ListaPVV.SelLength = Len(ListaPVV)
    ListaPVV.BackColor = &H80000016
End Sub
Private Sub ListaPvv_GotFocus()
    ListaPVV.SelStart = 0
    ListaPVV.SelLength = Len(ListaPVV)
    ListaPVV.BackColor = &H80000016
End Sub
Private Sub ListaPvv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: AjustaListaPvv: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub ListaPvv_LostFocus()
    ListaPVV.BackColor = &H80000005
    If Len(ListaPVV) <> 0 Then
       '***************************************************************************************************
       PosNeg = InStr(ListaPVV, "-")
       If PosNeg <> 0 Then
          ListaPVV = Replace(ListaPVV, "-", " ")
          ListaPVV = Left(ListaPVV, PosNeg - 1) + "-" + Mid(ListaPVV, PosNeg + 1)
       End If
       '***************************************************************************************************
       OkInv = True
       If InStr(ListaPVV, "-") = 0 Then OkInv = False
       '***************************************************************************************************
       If Mid(ListaPVV, 4, 1) = "," And Mid(ListaPVV, 15, 1) = "," And Mid(ListaPVV, 21, 1) = "/" And Mid(ListaPVV, 24, 1) = "/" Then OkInv = True
       If OkInv = False Then
           MsgBox "FORMATO DE INFORMAÇÃO INVALIDO ..." + Chr(13) + Chr(13) + "Use :  [% do IVA] - [Valor do Pvv]  [DD/MM/AAAA] " + Chr(13) + Chr(13) + "Ex: 0-14,50 ou 44,72-0 ou 44,72-0 01/02/2008", vbExclamation, "Atenção !!!"
           ListaPVV.SetFocus
           Exit Sub
       End If
    End If
End Sub
Private Sub TxtPvvLista_Change()
    ListaPVV = TxtPvvLista
    AjustaListaPvv
End Sub
Private Sub AjustaListaPvv()
   If Len(ListaPVV) <> 0 Then
      '***************************************************************************************************
       PosNeg = InStr(ListaPVV, "-")
       If PosNeg <> 0 Then
          ListaPVV = Replace(ListaPVV, "-", " ")
          ListaPVV = Left(ListaPVV, PosNeg - 1) + "-" + Mid(ListaPVV, PosNeg + 1)
       End If
       '***************************************************************************************************
       OkInv = True
       If InStr(ListaPVV, "-") = 0 Then OkInv = False
       If Mid(ListaPVV, 4, 1) = "," And Mid(ListaPVV, 15, 1) = "," And Mid(ListaPVV, 21, 1) = "/" And Mid(ListaPVV, 24, 1) = "/" Then OkInv = True
       If OkInv = False Then
           MsgBox "FORMATO DE INFORMAÇÃO INVALIDO ..." + Chr(13) + Chr(13) + "Use :  [% do IVA] - [Valor do Pvv]  [DD/MM/AAAA] " + Chr(13) + Chr(13) + "Ex: 0-14,50 ou 44,72-0 ou 44,72-0 01/02/2008", vbExclamation, "Atenção !!!"
           ListaPVV.SetFocus
           Exit Sub
       End If
    End If
    '*****************************************************************************************************************************
    If InStr(ListaPVV, "-") <> 0 Then
        Iva = MLeft(ListaPVV, "-")
        Pvv = MLeft(MRight(ListaPVV, "-"), " ")
        Dat = MRight(ListaPVV, " ")
    End If
    '*****************************************************************************************************************************
    If Mid(ListaPVV, 4, 1) = "," And Mid(ListaPVV, 15, 1) = "," And Mid(ListaPVV, 21, 1) = "/" And Mid(ListaPVV, 24, 1) = "/" Then
        Iva = Left(ListaPVV, 6)
        Pvv = Mid(ListaPVV, 7, 11)
        Dat = Mid(ListaPVV, 19, 10)
    End If
    '*****************************************************************************************************************************
    If Verifica_Data(Dat) = False Then
       Dat = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    If MVal(Iva) <> 0 And MVal(Pvv) <> 0 Then
       Pvv = 0
    End If
    ListaPVV = MFormat(Iva, "99#,##") + " " + MFormat(Pvv, "999999#,##") + " " + Dat
    ListaPVV.AddItem (MFormat(Iva, "99#,##") + " " + MFormat(Pvv, "999999#,##") + " " + Dat)
    
100
    For A = 0 To ListaPVV.ListCount - 2
        For B = A + 1 To ListaPVV.ListCount - 1
           If Right(ListaPVV.List(A), 10) = Right(ListaPVV.List(B), 10) Then
              ListaPVV.RemoveItem (B)
              GoTo 100
           End If
        Next B
    Next A
    ClassificarListaPvv
End Sub
Private Sub ClassificarListaPvv()
    Dim CpoTmp(9999)
    Max = ListaPVV.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = ListaPVV.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
               SWAP CpoTmp(AA), CpoTmp(BB)
            End If
        Next BB
    Next AA
    ListaPVV.Clear
    ListaPVV = ""
    Ac = ""
    For A = 0 To Max
        If Ac <> CpoTmp(A) Then
            If A = 0 Then
                ListaPVV = CpoTmp(A)
            End If
            ListaPVV.AddItem (CpoTmp(A))
        End If
        Ac = CpoTmp(A)
    Next A
End Sub
Private Sub CmdListaPvv_Click()
    Lista = ListaPVV
    If Lista = "" Then Exit Sub
    Dim CpoTmp(9999)
    AA = 0
    For A = 0 To ListaPVV.ListCount - 1
        If ListaPVV.List(A) <> Lista Then
            AA = AA + 1
            CpoTmp(AA) = ListaPVV.List(A)
        End If
    Next A
    ListaPVV.Clear
    For A = 1 To AA
        ListaPVV.AddItem (CpoTmp(A))
    Next A
    ClassificarListaPvv
    ListaPVV.SetFocus
End Sub
'***************************************************************************************************
'***************************************************************************************************
'***************************************************************************************************
Private Sub ListaPauta_Click()
    ListaPauta.SelStart = 0
    ListaPauta.SelLength = Len(ListaPauta)
    ListaPauta.BackColor = &H80000016
End Sub
Private Sub ListaPauta_GotFocus()
    ListaPauta.SelStart = 0
    ListaPauta.SelLength = Len(ListaPauta)
    ListaPauta.BackColor = &H80000016
End Sub
Private Sub ListaPauta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: AjustaListaPauta: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub ListaPauta_LostFocus()
    ListaPauta.BackColor = &H80000005
    If Len(ListaPauta) <> 0 Then
       '***************************************************************************************************
       PosNeg = InStr(ListaPauta, "-")
       If PosNeg <> 0 Then
            ListaPauta = Replace(ListaPauta, "-", " ")
            ListaPauta = Left(ListaPauta, PosNeg - 1) + "-" + Mid(ListaPauta, PosNeg + 1)
       End If
       '***************************************************************************************************
       OkInv = True
       If InStr(ListaPauta, "-") = 0 Then OkInv = False
       '***************************************************************************************************
       If Mid(ListaPauta, 6, 1) = "," And Mid(ListaPauta, 16, 1) = "," And Mid(ListaPauta, 25, 1) = "/" And Mid(ListaPauta, 28, 1) = "/" Then OkInv = True
       If OkInv = False Then
           MsgBox "FORMATO DE INFORMAÇÃO INVALIDO ..." + Chr(13) + Chr(13) + "Use :  [Valor do Icms] - [Valor do Ipi]  [DD/MM/AAAA]" + Chr(13) + Chr(13) + "Ex: 18,5011-14,50251  01/02/2008", vbExclamation, "Atenção !!!"
           ListaPauta.SetFocus
           Exit Sub
       End If
    End If
End Sub
Private Sub TxtPautaLista_Change()
    ListaPauta = TxtPautaLista
    AjustaListaPauta
End Sub
Private Sub AjustaListaPauta()
   If Len(ListaPauta) <> 0 Then
       '***************************************************************************************************
       PosNeg = InStr(ListaPauta, "-")
       If PosNeg <> 0 Then
             ListaPauta = Replace(ListaPauta, "-", " ")
             ListaPauta = Left(ListaPauta, PosNeg - 1) + "-" + Mid(ListaPauta, PosNeg + 1)
       End If
       '***************************************************************************************************
       OkInv = True
       If InStr(ListaPauta, "-") = 0 Then OkInv = False
       If Mid(ListaPauta, 6, 1) = "," And Mid(ListaPauta, 16, 1) = "," And Mid(ListaPauta, 25, 1) = "/" And Mid(ListaPauta, 28, 1) = "/" Then OkInv = True
       If OkInv = False Then
           MsgBox "FORMATO DE INFORMAÇÃO INVALIDO ..." + Chr(13) + Chr(13) + "Use :  [Valor do Icms] - [Valor do Ipi]  [DD/MM/AAAA]" + Chr(13) + Chr(13) + "Ex: 18,5011-14,50251  01/02/2008", vbExclamation, "Atenção !!!"
           ListaPauta.SetFocus
           Exit Sub
       End If
    End If
    '*****************************************************************************************************************************
    If InStr(ListaPauta, "-") <> 0 Then
        Icms = MLeft(ListaPauta, "-")
        Ipi = MLeft(MRight(ListaPauta, "-"), " ")
        Dat = MRight(ListaPauta, " ")
    End If
    '*****************************************************************************************************************************
    If Mid(ListaPauta, 6, 1) = "," And Mid(ListaPauta, 16, 1) = "," And Mid(ListaPauta, 25, 1) = "/" And Mid(ListaPauta, 28, 1) = "/" Then
        Icms = Left(ListaPauta, 10)
        Ipi = Mid(ListaPauta, 12, 10)
        Dat = Mid(ListaPauta, 23, 10)
    End If
    '*****************************************************************************************************************************
    If Verifica_Data(Dat) = False Then
       Dat = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    ListaPauta = MFormat(Icms, "9999#,####") + " " + MFormat(Ipi, "999#,#####") + " " + Dat
    ListaPauta.AddItem (MFormat(Icms, "9999#,####") + " " + MFormat(Ipi, "999#,#####") + " " + Dat)
    
100
    For A = 0 To ListaPauta.ListCount - 2
        For B = A + 1 To ListaPauta.ListCount - 1
           If Right(ListaPauta.List(A), 10) = Right(ListaPauta.List(B), 10) Then
              ListaPauta.RemoveItem (B)
              GoTo 100
           End If
           Icms = Left(ListaPauta.List(B), 10)
           Ipi = Mid(ListaPauta.List(B), 12, 10)
           If Icms = 0 And Ipi = 0 Then
              ListaPauta.RemoveItem (B)
              GoTo 100
           End If
        Next B
    Next A
    ClassificarListaPauta
End Sub
Private Sub ClassificarListaPauta()
    Dim CpoTmp(9999)
    Max = ListaPauta.ListCount - 1
    For AA = 0 To Max
        CpoTmp(AA) = ListaPauta.List(AA)
    Next AA
    For AA = 0 To Max - 1
        For BB = AA + 1 To Max
            If CDate(Right(CpoTmp(AA), 10)) < CDate(Right(CpoTmp(BB), 10)) Then
               SWAP CpoTmp(AA), CpoTmp(BB)
            End If
        Next BB
    Next AA
    ListaPauta.Clear
    ListaPauta = ""
    Ac = ""
    For A = 0 To Max
        If Ac <> CpoTmp(A) Then
            If A = 0 Then
                ListaPauta = CpoTmp(A)
            End If
            ListaPauta.AddItem (CpoTmp(A))
        End If
        Ac = CpoTmp(A)
    Next A
End Sub
Private Sub CmdListaPauta_Click()
    Lista = ListaPauta
    If Lista = "" Then Exit Sub
    Dim CpoTmp(9999)
    AA = 0
    For A = 0 To ListaPauta.ListCount - 1
        If ListaPauta.List(A) <> Lista Then
            AA = AA + 1
            CpoTmp(AA) = ListaPauta.List(A)
        End If
    Next A
    ListaPauta.Clear
    For A = 1 To AA
        ListaPauta.AddItem (CpoTmp(A))
    Next A
    ClassificarListaPauta
    ListaPauta.SetFocus
End Sub
Private Sub TxtCf_GotFocus()
    TxtCf.SelStart = 0
    TxtCf.SelLength = Len(TxtCf)
    If TxtCf.Width = 700 Then
        TxtCf.BackColor = &H80000016
    Else
        TxtCf.BackColor = &H80000005
    End If
End Sub
Private Sub TxtCf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
End Sub
Private Sub TxtCf_LostFocus()
    TxtCf.BackColor = &H80000005
    TxtCf.Width = 700
    TxtCf.Left = 2565
    MascTip = "###": MascCpo = TxtCf: Mascara: TxtCf = MascRet
End Sub
Private Sub FraFiscais_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    TxtCf.Width = 700
    TxtCf.Left = 2565
    TxtCf = Trim(Left(TxtCf, 3))
    DoEvents
End Sub
Private Sub TxtCf_DropDown()
    TxtCf.Width = 11000
    TxtCf.Left = 150
End Sub
Private Sub TxtCf_Click()
    TxtCf.Width = 700
    TxtCf.Left = 2565
    TxtCf = Trim(Left(TxtCf, 3))
End Sub
Private Sub TxtCreditoIcms_DblClick()
    If Trim(TxtCreditoIcms) = "" Then TxtCreditoIcms = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtCreditoIcms) = "X" Then TxtCreditoIcms = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoIcms_GotFocus()
    TxtCreditoIcms.SelStart = 0
    TxtCreditoIcms.SelLength = Len(TxtCreditoIcms)
    TxtCreditoIcms.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCreditoIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCreditoIcms_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoIcms_LostFocus()
    TxtCreditoIcms.BackColor = &H80000005
End Sub
Private Sub TxtDebitoIpi_DblClick()
    If Trim(TxtDebitoIpi) = "" Then TxtDebitoIpi = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDebitoIpi) = "X" Then TxtDebitoIpi = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDebitoIpi_GotFocus()
    TxtDebitoIpi.SelStart = 0
    TxtDebitoIpi.SelLength = Len(TxtDebitoIpi)
    TxtDebitoIpi.BackColor = &H80000016
End Sub
Private Sub TxtDebitoIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebitoIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDebitoIpi_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebitoIpi_LostFocus()
    TxtDebitoIpi.BackColor = &H80000005
End Sub
Private Sub TxtSintegraIpi_GotFocus()
    TxtSintegraIpi.SelStart = 0
    TxtSintegraIpi.SelLength = Len(TxtSintegraIpi)
    TxtSintegraIpi.BackColor = &H80000016
End Sub
Private Sub TxtSintegraIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSintegraIpi_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSintegraIpi_LostFocus()
    TxtSintegraIpi.BackColor = &H80000005
    If Len(TxtSintegraIpi) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtSintegraIpi: Mascara: TxtSintegraIpi = MascRet
    End If
End Sub
Private Sub TxtSintegraIcm_GotFocus()
    TxtSintegraIcm.SelStart = 0
    TxtSintegraIcm.SelLength = Len(TxtSintegraIcm)
    TxtSintegraIcm.BackColor = &H80000016
End Sub
Private Sub TxtSintegraIcm_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSintegraIcm_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSintegraIcm_LostFocus()
    TxtSintegraIcm.BackColor = &H80000005
    If Len(TxtSintegraIcm) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtSintegraIcm: Mascara: TxtSintegraIcm = MascRet
    End If
End Sub
Private Sub TxtSintegraReducao_GotFocus()
    TxtSintegraReducao.SelStart = 0
    TxtSintegraReducao.SelLength = Len(TxtSintegraReducao)
    TxtSintegraReducao.BackColor = &H80000016
End Sub
Private Sub TxtSintegraReducao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSintegraReducao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSintegraReducao_LostFocus()
    TxtSintegraReducao.BackColor = &H80000005
    If Len(TxtSintegraReducao) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtSintegraReducao: Mascara: TxtSintegraReducao = MascRet
    End If
End Sub
Private Sub TxtIbama_DblClick()
    If Trim(TxtIbama) = "" Then TxtIbama = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtIbama) = "X" Then TxtIbama = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtIbama_GotFocus()
    TxtIbama.SelStart = 0
    TxtIbama.SelLength = Len(TxtIbama)
    TxtIbama.BackColor = &H80000016
End Sub
Private Sub TxtIbama_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIbama_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtIbama_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIbama_LostFocus()
    TxtIbama.BackColor = &H80000005
End Sub
Private Sub TxtVendaME_DblClick()
    If Trim(TxtVendaME) = "" Then TxtVendaME = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtVendaME) = "X" Then TxtVendaME = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtVendaME_GotFocus()
    TxtVendaME.SelStart = 0
    TxtVendaME.SelLength = Len(TxtVendaME)
    TxtVendaME.BackColor = &H80000016
End Sub
Private Sub TxtVendaME_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVendaME_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtVendaME_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVendaME_LostFocus()
    TxtVendaME.BackColor = &H80000005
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
    If TxtCreditoPis <> "1" Then TxtCreditoPisPer = "0,00"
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
        MascTip = "999#,##": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
        CustoProduto
    End If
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
    If TxtCreditoCofins <> "1" Then TxtCreditoCofinsPer = "0,00"
End Sub
Private Sub TxtCreditoCofinsPer_GotFocus()
    TxtCreditoCofinsPer.SelStart = 0
    TxtCreditoCofinsPer.SelLength = Len(TxtCreditoCofinsPer)
    TxtCreditoCofinsPer.BackColor = &H80000016
End Sub
Private Sub TxtCreditoCofinsPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoCofinsPer_LostFocus()
    TxtCreditoCofinsPer.BackColor = &H80000005
    If Len(TxtCreditoCofinsPer) <> 0 Then
        If TxtCreditoCofins <> "1" Then TxtCreditoCofinsPer = "0,00"
        MascTip = "999#,##": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtDip_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDip.SelStart = 0
    TxtDip.SelLength = Len(TxtDip)
    TxtDip.BackColor = &H80000016
End Sub
Private Sub TxtDip_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDip = ""
        FocoPoint = True
        Set Foco = Me.TxtDip
        FrmGridCadProdutoTipi.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDip_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: DipPress = True: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDip_LostFocus()
    MensStatusBar ""
    TxtDip.BackColor = &H80000005
    If Len(TxtDip) <> 0 Then
        TxtDip = MFormat(TxtDip, "########")
        DescricaoDip
    End If
End Sub
Private Sub DescricaoDip()
    If TxtDip = "" Then Exit Sub
    If TxtDip = "00000000" Then Exit Sub
    If DipPress = False Then Exit Sub
    DipPress = False
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    SQL = " SELECT G1.Nome AS Grau01," + Chr(13)
    SQL = SQL + "  G2.Nome AS Grau02," + Chr(13)
    SQL = SQL + "  G3.Nome AS Grau03," + Chr(13)
    SQL = SQL + "  C1.Nome AS Nome  " + Chr(13)
    SQL = SQL + " FROM CadProdutoTipi C1," + Chr(13)
    SQL = SQL + " CadProdutoTipi G1," + Chr(13)
    SQL = SQL + " CadProdutoTipi G2," + Chr(13)
    SQL = SQL + " CadProdutoTipi G3" + Chr(13)
    SQL = SQL + " WHERE C1.Grau01 = G1.Codigo" + Chr(13)
    SQL = SQL + " AND   C1.Grau02 = G2.Codigo" + Chr(13)
    SQL = SQL + " AND   C1.Grau02 = G3.Codigo" + Chr(13)
    SQL = SQL + " AND   C1.Grau01 <> '00'" + Chr(13)
    SQL = SQL + " AND   C1.Codigo  = " + MSqlStr(TxtDip)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TabNavegacao.Tab = 3
        MsgBox Left(TxtDip, 2) + "-" + TblCons("Grau01") + vbCrLf + Left(TxtDip, 4) + "-" + TblCons("Grau02") + vbCrLf + Left(TxtDip, 6) + "-" + TblCons("Grau03") + vbCrLf + TxtDip + "-" + TblCons("Nome"), vbApplicationModal, "CÓDIGO DA TIPI P/ A DIP :" + TxtDip
        TabNavegacao.Tab = TabNavegacao.Tab + 1
    Else
        If TxtDip <> "" Then
            Me.Hide
            MsgBox "TIPI NÃO CADASTRADO", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 3
            Me.Show: DoEvents
            TabNavegacao.Tab = 3
            TxtDip.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtReposicaoCx_GotFocus()
    TxtReposicaoCx.SelStart = 0
    TxtReposicaoCx.SelLength = Len(TxtReposicaoCx)
    TxtReposicaoCx.BackColor = &H80000016
End Sub
Private Sub TxtReposicaoCx_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReposicaoCx_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        MascTip = "99999999#,##": MascCpo = TxtReposicaoCx: Mascara: TxtReposicaoCx = MascRet
        If MVal(TxtConversorFator) = 0 Then TxtConversorFator = 1
        If MVal(TxtCompraFator) = 0 Then TxtCompraFator = 1
        TxtReposicao = MVal(TxtReposicaoCx) / MVal(TxtCompraFator) * MVal(TxtConversorFator) + 0.00009
        MascTip = "999999#,####": MascCpo = TxtReposicao: Mascara: TxtReposicao = MascRet
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReposicaoCx_LostFocus()
    TxtReposicaoCx.BackColor = &H80000005
    If Len(TxtReposicaoCx) <> 0 Then
        On Error Resume Next
        CustoProduto
    End If
End Sub
Private Sub TxtReposicao_GotFocus()
    TxtReposicao.SelStart = 0
    TxtReposicao.SelLength = Len(TxtReposicao)
    TxtReposicao.BackColor = &H80000016
End Sub
Private Sub TxtReposicao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReposicao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "999999#,####": MascCpo = TxtReposicao: Mascara: TxtReposicao = MascRet
        TxtReposicaoCx = Val(Replace(TxtReposicao, ",", ".")) * Val(Replace(TxtCompraFator, ",", ".")) / Val(Replace(TxtConversorFator, ",", "."))
        MascTip = "99999999#,##": MascCpo = MVal(TxtReposicaoCx): Mascara: TxtReposicaoCx = MascRet
        TxtCustoBase.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReposicao_LostFocus()
    TxtReposicao.BackColor = &H80000005
    If Len(TxtReposicao) <> 0 Then
        CustoProduto
    End If
End Sub
Private Sub TxtCustoBase_GotFocus()
    If TxtCustoBase = "" And TxtRegistro <> "" Then TxtCustoBase = "0,00"
    TxtCustoBase.SelStart = 0
    TxtCustoBase.SelLength = Len(TxtCustoBase)
    TxtCustoBase.BackColor = &H80000016
End Sub
Private Sub TxtCustoBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustoBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtFrete.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCustoBase_LostFocus()
    TxtCustoBase.BackColor = &H80000005
    If Len(TxtCustoBase) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtCustoBase: Mascara: TxtCustoBase = MascRet
        If MVal(TxtCustoBase) > 100 Then TxtCustoBase.SetFocus: Exit Sub
        CustoProduto
    End If
End Sub
Private Sub OptFrete_Click(Index As Integer)
    If OptFrete(0).Value = True Then TxtFrete.SetFocus
    If OptFrete(1).Value = True Then LblFretevalor = "&Frete Valor :": TxtFreteValor.SetFocus
    If OptFrete(2).Value = True Then
        If MVal(TxtPesoLiquido) = 0 Then
            OptFrete(0).Value = True
            TxtFrete.SetFocus
            Exit Sub
        End If
        LblFretevalor = "&Valor por Kilo :": TxtFreteValor.SetFocus
    End If
    If OptFrete(3).Value = True Then LblFretevalor = "&Valor por " + LblCustoCx + " :": TxtFreteValor.SetFocus
End Sub
Private Sub TxtFrete_GotFocus()
    TxtFrete.SelStart = 0
    TxtFrete.SelLength = Len(TxtFrete)
    TxtFrete.BackColor = &H80000016
End Sub
Private Sub TxtFrete_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFrete_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFrete_LostFocus()
    TxtFrete.BackColor = &H80000005
    If Len(TxtFrete) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtFrete: Mascara: TxtFrete = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtFreteValor_GotFocus()
    TxtFreteValor.SelStart = 0
    TxtFreteValor.SelLength = Len(TxtFreteValor)
    TxtFreteValor.BackColor = &H80000016
End Sub
Private Sub TxtFreteValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFreteValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFreteValor_LostFocus()
    TxtFreteValor.BackColor = &H80000005
    If Len(TxtFreteValor) <> 0 Then
        If OptFrete(2).Value = True Then
            TxtFreteValor = MStr(MVal(TxtFreteValor) / MVal(TxtPesoLiquido))
            Perc = MVal(TxtFreteValor) / MVal(TxtReposicao) * 100
            MascTip = "999#,##": MascCpo = Perc: Mascara: TxtFrete = MascRet
        End If
        If OptFrete(3).Value = True Then
            TxtFreteValor = Val(Replace(TxtReposicao, ",", ".")) * Val(Replace(TxtCompraFator, ",", ".")) / Val(Replace(TxtConversorFator, ",", "."))
            Perc = MVal(TxtFreteValor) / MVal(TxtReposicao) * 100
            MascTip = "999#,##": MascCpo = Perc: Mascara: TxtFrete = MascRet
        End If
        MascTip = "999999#,####": MascCpo = TxtFreteValor: Mascara: TxtFreteValor = MascRet
        CustoProduto
        LblFretevalor = "&Frete Valor :"
    End If
End Sub
Private Sub TxtIpi_GotFocus()
    TxtIpi.SelStart = 0
    TxtIpi.SelLength = Len(TxtIpi)
    TxtIpi.BackColor = &H80000016
End Sub
Private Sub TxtIpi_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpi_LostFocus()
    TxtIpi.BackColor = &H80000005
    If Len(TxtIpi) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtIpi: Mascara: TxtIpi = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtIpiValor_GotFocus()
    TxtIpiValor.SelStart = 0
    TxtIpiValor.SelLength = Len(TxtIpiValor)
    TxtIpiValor.BackColor = &H80000016
End Sub
Private Sub TxtIpiValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIpiValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIpiValor_LostFocus()
    TxtIpiValor.BackColor = &H80000005
    If Len(TxtIpiValor) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtIpiValor: Mascara: TxtIpiValor = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtIcms_GotFocus()
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If Len(TxtIcms) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtIcmsValor_GotFocus()
    TxtIcmsValor.SelStart = 0
    TxtIcmsValor.SelLength = Len(TxtIcmsValor)
    TxtIcmsValor.BackColor = &H80000016
End Sub
Private Sub TxtIcmsValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcmsValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsValor_LostFocus()
    TxtIcmsValor.BackColor = &H80000005
    If Len(TxtIcmsValor) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtIcmsValor: Mascara: TxtIcmsValor = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtDesconto: Mascara: TxtDesconto = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtDescontoValor_GotFocus()
    TxtDescontoValor.SelStart = 0
    TxtDescontoValor.SelLength = Len(TxtDescontoValor)
    TxtDescontoValor.BackColor = &H80000016
End Sub
Private Sub TxtDescontoValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescontoValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescontoValor_LostFocus()
    TxtDescontoValor.BackColor = &H80000005
    If Len(TxtDescontoValor) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtDescontoValor: Mascara: TxtDescontoValor = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtDescontoNF_GotFocus()
    TxtDescontoNF.SelStart = 0
    TxtDescontoNF.SelLength = Len(TxtDescontoNF)
    TxtDescontoNF.BackColor = &H80000016
End Sub
Private Sub TxtDescontoNF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescontoNF_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescontoNF_LostFocus()
    TxtDescontoNF.BackColor = &H80000005
    If Len(TxtDescontoNF) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtDescontoNF: Mascara: TxtDescontoNF = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtDescontoMercadoria_GotFocus()
    TxtDescontoMercadoria.SelStart = 0
    TxtDescontoMercadoria.SelLength = Len(TxtDescontoMercadoria)
    TxtDescontoMercadoria.BackColor = &H80000016
End Sub
Private Sub TxtDescontoMercadoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescontoMercadoria_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescontoMercadoria_LostFocus()
    TxtDescontoMercadoria.BackColor = &H80000005
    If Len(TxtDescontoMercadoria) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtDescontoMercadoria: Mascara: TxtDescontoMercadoria = MascRet
        CustoProduto
    End If
End Sub
Private Sub TxtCustoFinal_GotFocus()
    TxtCustoFinal.SelStart = 0
    TxtCustoFinal.SelLength = Len(TxtCustoFinal)
    TxtCustoFinal.BackColor = &H80000016
End Sub
Private Sub TxtCustoFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustoFinal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustoFinal_LostFocus()
    TxtCustoFinal.BackColor = &H80000005
    If Len(TxtCustoFinal) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoFinal: Mascara: TxtCustoFinal = MascRet
    End If
End Sub
Private Sub TxtCustoIcms_GotFocus()
    TxtCustoIcms.SelStart = 0
    TxtCustoIcms.SelLength = Len(TxtCustoIcms)
    TxtCustoIcms.BackColor = &H80000016
End Sub
Private Sub TxtCustoIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustoIcms_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustoIcms_LostFocus()
    TxtCustoIcms.BackColor = &H80000005
    If Len(TxtCustoIcms) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoIcms: Mascara: TxtCustoIcms = MascRet
    End If
End Sub
Private Sub TxtCustoprazo_GotFocus()
    TxtCustoPrazo.SelStart = 0
    TxtCustoPrazo.SelLength = Len(TxtCustoPrazo)
    TxtCustoPrazo.BackColor = &H80000016
End Sub
Private Sub TxtCustoprazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustoprazo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustoprazo_LostFocus()
    TxtCustoPrazo.BackColor = &H80000005
    If Len(TxtCustoPrazo) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoPrazo: Mascara: TxtCustoPrazo = MascRet
    End If
End Sub
Private Sub TxtCustovista_GotFocus()
    TxtCustoVista.SelStart = 0
    TxtCustoVista.SelLength = Len(TxtCustoVista)
    TxtCustoVista.BackColor = &H80000016
End Sub
Private Sub TxtCustovista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustovista_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustovista_LostFocus()
    TxtCustoVista.BackColor = &H80000005
    If Len(TxtCustoVista) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoVista: Mascara: TxtCustoVista = MascRet
    End If
End Sub
Private Sub TxtCustoDevolucao_GotFocus()
    TxtCustoDevolucao.SelStart = 0
    TxtCustoDevolucao.SelLength = Len(TxtCustoDevolucao)
    TxtCustoDevolucao.BackColor = &H80000016
End Sub
Private Sub TxtCustoDevolucao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustoDevolucao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustoDevolucao_LostFocus()
    TxtCustoDevolucao.BackColor = &H80000005
    If Len(TxtCustoDevolucao) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoDevolucao: Mascara: TxtCustoDevolucao = MascRet
    End If
End Sub
Private Sub TxtCustoTransferencia_GotFocus()
    TxtCustoTransferencia.SelStart = 0
    TxtCustoTransferencia.SelLength = Len(TxtCustoTransferencia)
    TxtCustoTransferencia.BackColor = &H80000016
End Sub
Private Sub TxtCustoTransferencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtCustoTransferencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCustoTransferencia_LostFocus()
    TxtCustoTransferencia.BackColor = &H80000005
    If Len(TxtCustoTransferencia) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustoTransferencia: Mascara: TxtCustoTransferencia = MascRet
    End If
End Sub
Private Sub TxtMargem_GotFocus()
    TxtMargem.SelStart = 0
    TxtMargem.SelLength = Len(TxtMargem)
    TxtMargem.BackColor = &H80000016
End Sub
Private Sub TxtMargem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMargem_KeyPress(KeyAscii As Integer)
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
Private Sub TxtMargem_LostFocus()
    TxtMargem.BackColor = &H80000005
    If Len(TxtMargem) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtMargem: Mascara: TxtMargem = MascRet
        If MVal(TxtMargem) > 99.99 And MargemBurra = False Then
            MsgBox "Margem Invalida para Margem Inteligente ...", vbExclamation, "Atenção !!!"
            TxtMargem = "0,0"
            TxtMargem.SetFocus
        End If
        CustoProduto
    End If
End Sub
Private Sub TxtVenda_GotFocus()
    TxtVenda.SelStart = 0
    TxtVenda.SelLength = Len(TxtVenda)
    TxtVenda.BackColor = &H80000016
End Sub
Private Sub TxtVenda_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenda_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVenda_LostFocus()
    TxtVenda.BackColor = &H80000005
    If Len(TxtVenda) <> 0 Then
        MascTip = "999999#,##": MascCpo = TxtVenda: Mascara: TxtVenda = MascRet
    End If
End Sub
Private Sub TxtDataajuste_GotFocus()
    If Opcao = "I" And (TxtDataajuste = "" Or MVal(TxtDataajuste) = 0) Then
        TxtDataajuste = CStr(TblWorkEmp("Data"))
    End If
    TxtDataajuste.SelStart = 0
    TxtDataajuste.SelLength = Len(TxtDataajuste)
    TxtDataajuste.BackColor = &H80000016
End Sub
Private Sub TxtDataajuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataajuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDataajuste_LostFocus()
    TxtDataajuste.BackColor = &H80000005
    If Len(TxtDataajuste) <> 0 Then
        Set Foco = FrmCadProduto.TxtDataajuste
        MascTip = "##/##/####": MascCpo = TxtDataajuste: Mascara: TxtDataajuste = MascRet
    End If
End Sub
Private Sub TxtPromocao_GotFocus()
    TxtPromocao.SelStart = 0
    TxtPromocao.SelLength = Len(TxtPromocao)
    TxtPromocao.BackColor = &H80000016
End Sub
Private Sub TxtPromocao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPromocao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPromocao_LostFocus()
    TxtPromocao.BackColor = &H80000005
    If Len(TxtPromocao) <> 0 Then
        MascTip = "999#,##": MascCpo = TxtPromocao: Mascara: TxtPromocao = MascRet
    End If
End Sub
Private Sub TxtCoefPreco_GotFocus()
    TxtCoefPreco.SelStart = 0
    TxtCoefPreco.SelLength = Len(TxtCoefPreco)
    TxtCoefPreco.BackColor = &H80000016
End Sub
Private Sub TxtCoefPreco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCoefPreco_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCoefPreco_LostFocus()
    TxtCoefPreco.BackColor = &H80000005
    If Len(TxtCoefPreco) <> 0 Then
        MascTip = "999#,#####": MascCpo = TxtCoefPreco: Mascara: TxtCoefPreco = MascRet
    End If
End Sub
Private Sub TxtCampanha_GotFocus()
    TxtCampanha.SelStart = 0
    TxtCampanha.SelLength = Len(TxtCampanha)
    TxtCampanha.BackColor = &H80000016
End Sub
Private Sub TxtCampanha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCampanha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCampanha_LostFocus()
    TxtCampanha.BackColor = &H80000005
End Sub
Private Sub TxtCampanha2_GotFocus()
    TxtCampanha2.SelStart = 0
    TxtCampanha2.SelLength = Len(TxtCampanha2)
    TxtCampanha2.BackColor = &H80000016
End Sub
Private Sub TxtCampanha2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCampanha2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCampanha2_LostFocus()
    TxtCampanha2.BackColor = &H80000005
End Sub
Private Sub TxtLista_DblClick()
    If Trim(TxtLista) = "" Then TxtLista = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtLista) = "X" Then TxtLista = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLista_GotFocus()
    TxtLista.SelStart = 0
    TxtLista.SelLength = Len(TxtLista)
    TxtLista.BackColor = &H80000016
End Sub
Private Sub TxtLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLista_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLista_LostFocus()
    TxtLista.BackColor = &H80000005
End Sub
Private Sub TxtComissaoTabela_DblClick()
    If Trim(TxtComissaoTabela) = "" Then TxtComissaoTabela = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtComissaoTabela) = "X" Then TxtComissaoTabela = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtComissaoTabela_GotFocus()
    TxtComissaoTabela.SelStart = 0
    TxtComissaoTabela.SelLength = Len(TxtComissaoTabela)
    TxtComissaoTabela.BackColor = &H80000016
End Sub
Private Sub TxtComissaoTabela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComissaoTabela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtComissaoTabela_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissaoTabela_LostFocus()
    TxtComissaoTabela.BackColor = &H80000005
End Sub

Private Sub TxtTabelado_DblClick()
    If Trim(TxtTabelado) = "" Then TxtTabelado = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtTabelado) = "X" Then TxtTabelado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTabelado_GotFocus()
    TxtTabelado.SelStart = 0
    TxtTabelado.SelLength = Len(TxtTabelado)
    TxtTabelado.BackColor = &H80000016
End Sub
Private Sub TxtTabelado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTabelado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtTabelado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTabelado_LostFocus()
    TxtTabelado.BackColor = &H80000005
End Sub
Private Sub TxtSetor_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSetor.SelStart = 0
    TxtSetor.SelLength = Len(TxtSetor)
    TxtSetor.BackColor = &H80000016
End Sub
Private Sub TxtSetor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSetor = ""
        FocoPoint = True
        Set Foco = FrmCadProduto.TxtSetor
        FrmGridCadProdutoSetor.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSetor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSetor_LostFocus()
    TxtSetor.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSetor) <> 0 Then
        MascTip = "##": MascCpo = TxtSetor: Mascara: TxtSetor = MascRet
        DescricaoSetor
    Else
        LblSetorDescricao.Caption = ""
    End If
End Sub
Private Sub DescricaoSetor()
    If TxtSetor = "" Then LblSetorDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TxtSetor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Servico = False
    If Not (TblCons.EOF) Then
        LblSetorDescricao.Caption = TblCons("Nome")
        If TblCons("Servico") = "X" Then
           Servico = True
        End If
    Else
        LblSetorDescricao.Caption = ""
        If TxtSetor <> "" Then
            MsgBox "Setor Não Cadastrado", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 0
            TxtSetor.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGemsSaida_DblClick()
    If Trim(TxtGemsSaida) = "" Then TxtGemsSaida = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtGemsSaida) = "X" Then TxtGemsSaida = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGemsSaida_GotFocus()
    TxtGemsSaida.SelStart = 0
    TxtGemsSaida.SelLength = Len(TxtGemsSaida)
    TxtGemsSaida.BackColor = &H80000016
End Sub
Private Sub TxtGemsSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGemsSaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtGemsSaida_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGemsSaida_LostFocus()
    TxtGemsSaida.BackColor = &H80000005
End Sub
Private Sub TxtNaoTrocaFor_DblClick()
    If Trim(TxtNaoTrocaFor) = "" Then TxtNaoTrocaFor = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtNaoTrocaFor) = "X" Then TxtNaoTrocaFor = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNaoTrocaFor_GotFocus()
    TxtNaoTrocaFor.SelStart = 0
    TxtNaoTrocaFor.SelLength = Len(TxtNaoTrocaFor)
    TxtNaoTrocaFor.BackColor = &H80000016
End Sub
Private Sub TxtNaoTrocaFor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNaoTrocaFor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtNaoTrocaFor_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNaoTrocaFor_LostFocus()
    TxtNaoTrocaFor.BackColor = &H80000005
End Sub
Private Sub TxtNaoTrocaCli_DblClick()
    If Trim(TxtNaoTrocaCli) = "" Then TxtNaoTrocaCli = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtNaoTrocaCli) = "X" Then TxtNaoTrocaCli = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNaoTrocaCli_GotFocus()
    TxtNaoTrocaCli.SelStart = 0
    TxtNaoTrocaCli.SelLength = Len(TxtNaoTrocaCli)
    TxtNaoTrocaCli.BackColor = &H80000016
End Sub
Private Sub TxtNaoTrocaCli_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNaoTrocaCli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtNaoTrocaCli_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNaoTrocaCli_LostFocus()
    TxtNaoTrocaCli.BackColor = &H80000005
End Sub
Private Sub TxtCustomedio_GotFocus()
    TxtCustomedio.SelStart = 0
    TxtCustomedio.SelLength = Len(TxtCustomedio)
    TxtCustomedio.BackColor = &H80000016
End Sub
Private Sub TxtCustomedio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCustomedio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCustomedio_LostFocus()
    TxtCustomedio.BackColor = &H80000005
    If Len(TxtCustomedio) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtCustomedio: Mascara: TxtCustomedio = MascRet
    End If
End Sub
Private Sub TxtData_GotFocus()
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
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        MascTip = "999999#,####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtEstoque_GotFocus()
    TxtEstoque.SelStart = 0
    TxtEstoque.SelLength = Len(TxtEstoque)
    TxtEstoque.BackColor = &H80000016
End Sub
Private Sub TxtEstoque_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoque_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstoque_LostFocus()
    TxtEstoque.BackColor = &H80000005
    If Len(TxtEstoque) <> 0 Then
        MascTip = "9999999#,#######": MascCpo = TxtEstoque: Mascara: TxtEstoque = MascRet
    End If
End Sub
Private Sub TxtTabela_GotFocus()
    If TxtTabela = "" Then TxtTabela = TxtVenda
    TxtTabela.SelStart = 0
    TxtTabela.SelLength = Len(TxtTabela)
    TxtTabela.BackColor = &H80000016
End Sub
Private Sub TxtTabela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtTabela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTabela_LostFocus()
    TxtTabela.BackColor = &H80000005
    If Len(TxtTabela) <> 0 Then
        LogTab = False: If TxtTabelado = "X" Then LogTab = True
        TxtTabela = PrecoArredondado(TxtTabela)
        MascTip = "999999#,##": MascCpo = TxtTabela: Mascara: TxtTabela = MascRet
    End If
End Sub
Private Sub MCalcDac()
    If MVal(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtCodigo = Left(TxtCodigo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub MCalcDacVinculo()
    If MVal(TxtVinculo) = 0 Then TxtVinculo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtVinculo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtVinculo = Left(TxtVinculo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub Exportar()
    SQL = " SELECT Count(CadProduto.Codigo) AS Linhas FROM CadProduto WHERE CadProduto.UltimaAlteracao IS NOT  NULL "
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
        Msg = MsgBox(Ms$, vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = " SELECT * FROM CadProduto WHERE CadProduto.UltimaAlteracao IS NOT  NULL "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Open "F:\Integrado\" + CaminhoOracle + "\Tmp\CadProd.Txt" For Append As #1
            TblCons.MoveFirst
100
            Print #1, "Codigo"; Tab(20); TblCons("Codigo")
            Print #1, "Classe"; Tab(20); TblCons("Classe")
            Print #1, "Classificacao"; Tab(20); TblCons("Classificacao")
            If Not (IsNull(TblCons("ClassificacaoOld"))) Then
                Print #1, "ClassificacaoOld"; Tab(20); TblCons("ClassificacaoOld")
            Else
                Print #1, "ClassificacaoOld"; Tab(20); TblCons("Classificacao")
            End If
            Print #1, "Grupo"; Tab(20); TblCons("Grupo")
            Print #1, "Especificacao"; Tab(20); TblCons("Especificacao")
            Print #1, "Nome"; Tab(20); TblCons("Nome")
            Print #1, "Referencia"; Tab(20); TblCons("Referencia")
            Print #1, "NomeReduzido"; Tab(20); TblCons("NomeReduzido")
            Print #1, "NomeComplementar"; Tab(20); TblCons("NomeComplementar")
            Print #1, "Capacidade"; Tab(20); TblCons("Capacidade")
            Print #1, "Unidade"; Tab(20); TblCons("Unidade")
            Print #1, "Ean"; Tab(20); TblCons("Ean")
            Print #1, "Ean13"; Tab(20); TblCons("Ean13")
            Print #1, "Dum14"; Tab(20); TblCons("Dum14")
            Print #1, "Vinculo"; Tab(20); TblCons("Vinculo")
            Print #1, "PesoLiquido"; Tab(20); TblCons("PesoLiquido")
            Print #1, "PesoBruto"; Tab(20); TblCons("PesoBruto")
            Print #1, "Armazenagem"; Tab(20); TblCons("Armazenagem")
            Print #1, "Minimo"; Tab(20); TblCons("Minimo")
            Print #1, "Maximo"; Tab(20); TblCons("Maximo")
            Print #1, "Planilha"; Tab(20); TblCons("Planilha")
            Print #1, "EtiquetaQtd"; Tab(20); TblCons("EtiquetaQtd")
            Print #1, "EtiquetaTipo"; Tab(20); TblCons("EtiquetaTipo")
            Print #1, "CompraFator"; Tab(20); TblCons("CompraFator")
            Print #1, "CompraUnidade"; Tab(20); TblCons("Unidade")
            Print #1, "ConversorFator"; Tab(20); TblCons("ConversorFator")
            Print #1, "ConversorUnidade"; Tab(20); TblCons("ConversorUnidade")
            Print #1, "CompraMinimo"; Tab(20); TblCons("CompraMinima")
            Print #1, "DescAtacado"; Tab(20); TblCons("DescAtacado")
            Print #1, "Compraseguranca"; Tab(20); TblCons("Compraseguranca")
            Print #1, "CompraTmpRep"; Tab(20); TblCons("CompraTmpRep")
            Print #1, "Reposicao"; Tab(20); TblCons("Reposicao")
            Print #1, "Frete"; Tab(20); TblCons("Frete")
            Print #1, "FreteValor"; Tab(20); TblCons("FreteValor")
            Print #1, "IPI"; Tab(20); TblCons("IPI")
            Print #1, "IPIValor"; Tab(20); TblCons("IPIValor")
            Print #1, "ICM"; Tab(20); TblCons("ICM")
            Print #1, "ICMValor"; Tab(20); TblCons("ICMValor")
            Print #1, "Desconto"; Tab(20); TblCons("Desconto")
            Print #1, "DescontoValor"; Tab(20); TblCons("DescontoValor")
            Print #1, "CustoIcms"; Tab(20); TblCons("CustoIcms")
            Print #1, "CustoPrazo"; Tab(20); TblCons("CustoPrazo")
            Print #1, "CustoVista"; Tab(20); TblCons("CustoVista")
            Print #1, "Margem"; Tab(20); TblCons("Margem")
            Print #1, "Tabela"; Tab(20); TblCons("Tabela")
            Print #1, "Venda"; Tab(20); TblCons("Venda")
            Print #1, "DataAjuste"; Tab(20); TblCons("DataAjuste")
            Print #1, "Promocao"; Tab(20); TblCons("Promocao")
            Print #1, "Lista"; Tab(20); TblCons("Lista")
            Print #1, "Decreto"; Tab(20); TblCons("Decreto")
            Print #1, "Departamento"; Tab(20); TblCons("Departamento")
            Print #1, "Situacao"; Tab(20); TblCons("Situacao")
            Print #1, "SituacaoFE"; Tab(20); TblCons("SituacaoFE")
            Print #1, "DIP"; Tab(20); TblCons("DIP")
            Print #1, "Cadastro"; Tab(20); TblCons("Cadastro")
            Print #1, String(80, "-")
            If TblCons.EOF Then GoTo 200
            TblCons.MoveNext
            If TblCons.EOF Then GoTo 200
            GoTo 100
200
            Set TblCons = Nothing
            Close 1
            SQL = "UPDATE CadProduto SET "
            SQL = SQL + " UltimaAlteracao = NULL"
            AbreTabela.SqlSELECT (SQL)
            Screen.MousePointer = 0
        End If
    End If
End Sub
Private Sub GeraClasse()
    SQL = " SELECT * FROM CadProdutoClasse Order By Codigo Desc"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    Max = 99999
    While Not (TblCons.EOF)
        MascTip = "#####-#": MascCpo = Max * 10: Mascara
        Calcular = 0: WZA = Left(MascRet, 5)
        For AA = 1 To Len(WZA)
            Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
        Next AA
        DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
        If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
        MascRet = Left(MascRet, 5) + "-" + Right(Str(Calcular), 1)
        Max = Max - 1
        Arquivo.BeginTrans
        SQL = " INSERT INTO CadProduto(" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Especie," + Chr(13)
        SQL = SQL + " Classe," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Grupo," + Chr(13)
        SQL = SQL + " Especificacao," + Chr(13)
        SQL = SQL + " Unidade," + Chr(13)
        SQL = SQL + " Nome)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
        SQL = SQL + AspTip + Mid(TblCons("Codigo"), 1, 1) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + Mid(TblCons("Codigo"), 1, 5) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + Mid(TblCons("Codigo"), 1, 5) + "000" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "9" + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlStr("N") + ", " + Chr(13)
        SQL = SQL + AspTip + "UN" + AspTip + ", " + Chr(13)
        Nome = Replace(TblCons("Nome"), "'", "´")
        SQL = SQL + AspTip + Nome + AspTip + ") "
        AbreTabela.SqlSELECT (SQL)
        Arquivo.CommitTrans
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub AtualizaCusto()
    Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\CusProd.Txt"
    If Not (ArquivExiste(Arq)) Then
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    Dim Masc(99) As String
    Dim CpoTmp(99) As String
    Dim Cp(99) As String
    Dim CpGem(99) As String
    Tabela = "CadProduto"
    Open Arq For Input As #1
    NCpo = 0: NLin = 0
    While Not (EOF(1))
        Line Input #1, WW
        If Left(WW, 3) = "---" Then GoTo 100
        NCpo = NCpo + 1
        CpoTmp(NCpo) = Trim(Left(WW, 29))
        Masc(NCpo) = Trim(Mid(WW, 30))
    Wend
100
    While Not (EOF(1))
        For A = 1 To NCpo
            Line Input #1, Cp(A)
            NLin = NLin + 1
        Next A
        If Val(Cp(1)) = 0 Then GoTo 100
        For A = 1 To NCpo
            For B = 1 To Len(Cp(A))
                If Mid(Cp(A), B, 1) = "'" Then Mid(Cp(A), B, 1) = " "
                If Mid(Cp(A), B, 1) = Chr(34) Then Mid(Cp(A), B, 1) = " "
            Next B
        Next A
        For A = 1 To NCpo
            If Len(Trim(Cp(A))) = 0 Then
                Cp(A) = " NULL "
                GoTo 200
            End If
            If Left(Masc(A), 1) = "A" Then
                Tam = Val(Mid(Masc(A), 2))
                Cp(A) = AspTip + Trim(Left(Cp(A), Tam)) + AspTip
                GoTo 200
            End If
            If Masc(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Cp(A): Mascara
                Cp(A) = MascRetSql
                GoTo 200
            End If
            MascTip = Masc(A): MascCpo = Cp(A): Mascara
            Cp(A) = MSqlStr(MascRet)
200
        Next A
        '************************************************************************************************************************
        SQL = "UPDATE " + Tabela + " SET " + Chr(13)
        For A = 1 To NCpo
            If A = NCpo Then
                SQL = SQL + CpoTmp(A) + "=" + Cp(A) + Chr(13)
            Else
                SQL = SQL + CpoTmp(A) + "=" + Cp(A) + " ," + Chr(13)
            End If
        Next A
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + CpoTmp(1) + "=" + Cp(1)
        AbreTabela.SqlSELECT (SQL)
    Wend
    Close #1
    Arquivo.CommitTrans
    Kill Arq
    Screen.MousePointer = 0
End Sub
Public Function CustoProduto(Optional ByVal Empresa As String = "XX")
    If MVal(TxtCodigo) = 0 Then Exit Function
    If Empresa = "XX" Then Empresa = EmpresaMestre
    Lista = MNull(TxtLista)
    If Opcao = "I" And MVal(TxtMargem) = 0 Then TxtMargem = "0,001"
    '*****************************************************************************************************************************
    SQL = " SELECT Aliquota FROM CadProdutoDepartamento WHERE Codigo = " + MSqlStr(TxtDepartamento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Aliquota = TblCons("Aliquota")
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Dim VlrReposicaoCx As Double
    Dim VlrFrete As Double
    Dim VlrIpi As Double
    Dim VlrIcms As Double
    Dim VlrDesconto As Double
    Dim VlrCustoFinal As Double
    Dim VlrCustoIcms As Double
    Dim VlrCustoVista As Double
    Dim VlrCustoPrazo As Double
    Dim VlrCustoDevolucao As Double
    Dim VlrCustoTransferencia As Double
    Dim VlrVenda As Double
    '****************************************************************************************************************************
    Call CalculaCustoProduto( _
    Empresa, _
    MVal(TxtCustoBase), _
    MVal(TxtReposicao), VlrReposicaoCx, _
    MVal(TxtFrete), VlrFrete, _
    MVal(TxtIpi), VlrIpi, _
    MVal(TxtCreditoPisPer), MVal(TxtCreditoCofinsPer), _
    MVal(TxtIcms), MVal(Aliquota), VlrIcms, _
    MVal(TxtDesconto), VlrDesconto, _
    MVal(TxtDescontoNF), MVal(TxtDescontoMercadoria), _
    MVal(TxtConversorFator), MVal(TxtCompraFator), _
    VlrCustoFinal, _
    VlrCustoIcms, _
    VlrCustoVista, _
    VlrCustoPrazo, _
    VlrCustoDevolucao, _
    VlrCustoTransferencia, _
    MVal(TxtMargem), VlrVenda, _
    Lista = "X")
    '*****************************************************************************************************************************
    MascTip = "99999999#,##": MascCpo = VlrReposicaoCx: Mascara: TxtReposicaoCx = MascRet
    MascTip = "999999#,####": MascCpo = VlrFrete: Mascara: TxtFreteValor = MascRet
    MascTip = "999999#,####": MascCpo = VlrIpi: Mascara: TxtIpiValor = MascRet
    MascTip = "999999#,####": MascCpo = VlrIcms: Mascara: TxtIcmsValor = MascRet
    MascTip = "999999#,####": MascCpo = VlrDesconto: Mascara: TxtDescontoValor = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoFinal: Mascara: TxtCustoFinal = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoIcms: Mascara: TxtCustoIcms = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoPrazo: Mascara: TxtCustoPrazo = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoVista: Mascara: TxtCustoVista = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoDevolucao: Mascara: TxtCustoDevolucao = MascRet
    MascTip = "999999#,####": MascCpo = VlrCustoTransferencia: Mascara: TxtCustoTransferencia = MascRet
    MascTip = "999999#,##": MascCpo = VlrVenda: Mascara: TxtVenda = MascRet
    '*****************************************************************************************************************************
End Function
Private Sub VerificaCodigoPadrao()
    SQL = " SELECT COUNT(*) FROM CodigoPadrao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        MsgBox "NÃO INTERROMPA O PROCESSO ..." + Chr(13) + Chr(13) + "Será gerado agora a tabela CodigoPadrao com 99999 Registro", vbExclamation, "Atenção !!!"
        Screen.MousePointer = vbHourglass
            Arquivo.BeginTrans
            For A = 1 To 99999
                If A / 9999 - Int(A / 9999) = 0 Then
                    Screen.MousePointer = 0
                    MsgBox "GERADO " + CStr(A / 9999 * 10) + " %", vbExclamation, "Atenção !!!"
                    Screen.MousePointer = vbHourglass
                    DoEvents
                End If
                Calcular = 0: WZA = MFormat(A, "#####")
                For AA = 1 To Len(WZA)
                    Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
                Next AA
                DACR = Calcular - Fix(Calcular / 11) * 11: DACV = 11 - DACR
                If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
                Codigo = WZA + "-" + Right(Str(Calcular), 1)
                SQL = " INSERT INTO CodigoPadrao (Codigo) VALUES (" + MSqlStr(Codigo) + ")"
                AbreTabela.SqlSELECT (SQL)
            Next A
        Arquivo.CommitTrans
        Screen.MousePointer = 0
    End If
End Sub
Private Sub AjustarDecretos()
     Limpa_Campos
     Ativa_Botao
     Arquivo.BeginTrans
     Me.Show: DoEvents
     '*****************************************************************************************************************************
     Me.Caption = "AGUARDE ... AJUSTANDO DECRETOS": DoEvents
     '*****************************************************************************************************************************
     '********************************************* DECRETO **********************************************************************
     '*****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     SQL = " SELECT Codigo,Decreto" + Chr(13)
     SQL = SQL + " FROM CadProdutoDecreto" + Chr(13)
     SQL = SQL + " WHERE (Codigo ,Data) IN (SELECT Codigo,MAX(Data) FROM CadProdutoDecreto WHERE Data  <= SYSDATE GROUP BY Codigo)" + Chr(13)
     SQL = SQL + " MINUS" + Chr(13)
     SQL = SQL + " SELECT Codigo,Decreto FROM CadProduto" + Chr(13)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         Reg = 0
         While Not (TblCons.EOF)
             SQL = "UPDATE CadProduto SET Decreto = " + MSqlStr(TblCons("Decreto")) + " WHERE Codigo = " + MSqlStr(TblCons("Codigo"))
             AbreTabela.SqlSELECT (SQL)
             Reg = Reg + 1
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0
     Me.Hide
     If Reg > 0 Then
         MsgBox "Decretos Agendados Ajustados :" + CStr(Reg) + " Registro(s)", vbExclamation, "Atenção !!!"
     End If
     Me.Show: DoEvents
     '*****************************************************************************************************************************
     Me.Caption = "AGUARDE ... AJUSTANDO DEPARTAMENTOS": DoEvents
     '*****************************************************************************************************************************
     '*****************************************************************************************************************************
     '********************************************* DEPARTAMENTO *****************************************************************
     '*****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     SQL = " SELECT Produto,Codigo " + Chr(13)
     SQL = SQL + " FROM CadProdutoDeptoHis" + Chr(13)
     SQL = SQL + " WHERE (Produto ,Inicio) IN (SELECT Produto,MAX(Inicio) FROM CadProdutoDeptoHis WHERE Inicio  <= SYSDATE GROUP BY Produto)" + Chr(13)
     SQL = SQL + " MINUS" + Chr(13)
     SQL = SQL + " SELECT Codigo,Departamento FROM CadProduto" + Chr(13)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         Reg = 0
         While Not (TblCons.EOF)
             SQL = "UPDATE CadProduto SET Departamento = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
             AbreTabela.SqlSELECT (SQL)
             Reg = Reg + 1
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0
     Me.Hide
     If Reg > 0 Then
         MsgBox "Departamentos Agendados Ajustados :" + CStr(Reg) + " Registro(s)", vbExclamation, "Atenção !!!"
     End If
     Me.Show: DoEvents
     '*****************************************************************************************************************************
     Me.Caption = "AGUARDE ... AJUSTANDO SITUAÇÃO TRIBUTÁRIA": DoEvents
     '*****************************************************************************************************************************
     '*****************************************************************************************************************************
     '********************************************* SITUACAO *********************************************************************
     '*****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     SQL = " SELECT Produto,Codigo " + Chr(13)
     SQL = SQL + " FROM CadProdutoSTrib" + Chr(13)
     SQL = SQL + " WHERE (Produto ,Inicio) IN (SELECT Produto,MAX(Inicio) FROM CadProdutoSTrib WHERE Inicio  <= SYSDATE GROUP BY Produto)" + Chr(13)
     SQL = SQL + " MINUS" + Chr(13)
     SQL = SQL + " SELECT Codigo,Situacao FROM CadProduto" + Chr(13)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         Reg = 0
         While Not (TblCons.EOF)
             SQL = "UPDATE CadProduto SET Situacao = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
             AbreTabela.SqlSELECT (SQL)
             Reg = Reg + 1
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0
     Me.Hide
     If Reg > 0 Then
         MsgBox "Situações Agendadas Ajustados :" + CStr(Reg) + " Registro(s)", vbExclamation, "Atenção !!!"
     End If
     Me.Show: DoEvents
     '*****************************************************************************************************************************
     Me.Caption = "AGUARDE ... AJUSTANDO SITUAÇÃO TRIBUTÁRIA FE": DoEvents
     '*****************************************************************************************************************************
     '********************************************* SITUACAOFE *******************************************************************
     '*****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     SQL = " SELECT Produto,Codigo " + Chr(13)
     SQL = SQL + " FROM CadProdutoSTribFE" + Chr(13)
     SQL = SQL + " WHERE (Produto ,Inicio) IN (SELECT Produto,MAX(Inicio) FROM CadProdutoSTribFE WHERE Inicio  <= SYSDATE GROUP BY Produto)" + Chr(13)
     SQL = SQL + " MINUS" + Chr(13)
     SQL = SQL + " SELECT Codigo,SituacaoFE FROM CadProduto" + Chr(13)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         Reg = 0
         While Not (TblCons.EOF)
             SQL = "UPDATE CadProduto SET SituacaoFE = " + MSqlStr(TblCons("Codigo")) + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
             AbreTabela.SqlSELECT (SQL)
             Reg = Reg + 1
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0
     Me.Hide
     If Reg > 0 Then
         MsgBox "Situações Agendadas Ajustados :" + CStr(Reg) + " Registro(s)", vbExclamation, "Atenção !!!"
     End If
     '*****************************************************************************************************************************
     Arquivo.CommitTrans
     '*****************************************************************************************************************************
     Me.Show: DoEvents
End Sub
Private Sub Form_Unload(Cancel As Integer)
    AjustarDecretos
    ServerOk = ""
    ToolTip.Destroy
    FrmCadProdutoDemonstrativo.Hide
End Sub



