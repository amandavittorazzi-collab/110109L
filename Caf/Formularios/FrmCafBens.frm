VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCafBens 
   Caption         =   "Cadastro de Bens-Patrimônio"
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
   Icon            =   "FrmCafBens.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6070
      Left            =   10
      TabIndex        =   0
      Top             =   300
      Width           =   11460
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10830
         TabIndex        =   216
         ToolTipText     =   "EFETIVAR"
         Top             =   5280
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCafBens.frx":030A
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4980
         Left            =   80
         TabIndex        =   1
         Top             =   150
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   8784
         _Version        =   393216
         Tabs            =   4
         Tab             =   3
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCafBens.frx":0BE4
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FraCadastroPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Componentes/Em Formação"
         TabPicture(1)   =   "FrmCafBens.frx":0C00
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "LblNavegacao(1)"
         Tab(1).Control(1)=   "LblNavegacao(0)"
         Tab(1).Control(2)=   "LblVrBaseCompl"
         Tab(1).Control(3)=   "LblUfirBaseCompl"
         Tab(1).Control(4)=   "LblCreditoIcmsCompl"
         Tab(1).Control(5)=   "LblCreditoIcmsStCompl"
         Tab(1).Control(6)=   "LblCreditoIcmsCtCompl"
         Tab(1).Control(7)=   "LblCreditoIcmsDaCompl"
         Tab(1).Control(8)=   "LblIcmsDifalCompl"
         Tab(1).Control(9)=   "FraFormacaoPrincipal"
         Tab(1).Control(10)=   "TxtVrBaseCompl"
         Tab(1).Control(11)=   "TxtUfirBaseCompl"
         Tab(1).Control(12)=   "TxtCreditoIcmsCompl"
         Tab(1).Control(13)=   "TxtCreditoIcmsStCompl"
         Tab(1).Control(14)=   "TxtCreditoIcmsCtCompl"
         Tab(1).Control(15)=   "TxtCreditoIcmsDaCompl"
         Tab(1).Control(16)=   "TxtIcmsDifalCompl"
         Tab(1).ControlCount=   17
         TabCaption(2)   =   "Distribuição Física do Bens"
         TabPicture(2)   =   "FrmCafBens.frx":0C1C
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Label13"
         Tab(2).Control(1)=   "Label14"
         Tab(2).Control(2)=   "LblNavegacao(2)"
         Tab(2).Control(3)=   "LblNavegacao(3)"
         Tab(2).Control(4)=   "FraEmpenhoPrincipal"
         Tab(2).Control(5)=   "TxtFatorDistribuido"
         Tab(2).Control(6)=   "TxtFatorDisp"
         Tab(2).ControlCount=   7
         TabCaption(3)   =   "Ciap"
         TabPicture(3)   =   "FrmCafBens.frx":0C38
         Tab(3).ControlEnabled=   -1  'True
         Tab(3).Control(0)=   "FraCiapPrincipal"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         Begin VB.TextBox TxtIcmsDifalCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -65430
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   135
            Top             =   3675
            Width           =   1300
         End
         Begin VB.TextBox TxtCreditoIcmsDaCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -66730
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   133
            Top             =   3680
            Width           =   1300
         End
         Begin VB.TextBox TxtCreditoIcmsCtCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -68030
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   131
            Top             =   3680
            Width           =   1300
         End
         Begin VB.TextBox TxtCreditoIcmsStCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -69330
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   129
            Top             =   3680
            Width           =   1300
         End
         Begin VB.Frame FraCiapPrincipal 
            Height          =   4580
            Left            =   100
            TabIndex        =   167
            Top             =   360
            Width           =   11100
            Begin VB.TextBox TxtBaixaChaveNfe 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1905
               MaxLength       =   44
               TabIndex        =   205
               Top             =   3720
               Width           =   4800
            End
            Begin VB.TextBox TxtChaveNfe 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1905
               MaxLength       =   44
               TabIndex        =   203
               Top             =   3390
               Width           =   4800
            End
            Begin VB.TextBox TxtVinculo 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1170
               MaxLength       =   10
               TabIndex        =   200
               Top             =   2955
               Width           =   1220
            End
            Begin VB.Frame Frame3 
               Caption         =   "Datas para Calculos de Apropiação de Crédito Icms"
               Height          =   2385
               Left            =   6500
               TabIndex        =   179
               Top             =   180
               Width           =   4500
               Begin VB.TextBox TxtParcela 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1065
                  MaxLength       =   2
                  TabIndex        =   181
                  Top             =   330
                  Width           =   400
               End
               Begin VB.TextBox TxtCiapInicialParcela 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   2355
                  MaxLength       =   2
                  TabIndex        =   190
                  Top             =   1380
                  Width           =   400
               End
               Begin VB.TextBox TxtExtemporaneoFinal 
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
                  MaxLength       =   10
                  TabIndex        =   195
                  ToolTipText     =   "Data Final do Calculo do Ciap (Duplo Click para data Ult.Dia Data Sistema)"
                  Top             =   1980
                  Width           =   1200
               End
               Begin VB.TextBox TxtExtemporaneoInicial 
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
                  Left            =   1830
                  MaxLength       =   10
                  TabIndex        =   193
                  ToolTipText     =   "Data do Inicio do Calculo do Ciap-Duplo click para trazer a data de aquisição"
                  Top             =   1980
                  Width           =   1200
               End
               Begin VB.TextBox TxtCiapInicial 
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
                  Left            =   300
                  MaxLength       =   10
                  TabIndex        =   184
                  ToolTipText     =   "Data do Inicio do Calculo do Ciap-Duplo click para trazer a data de aquisição"
                  Top             =   885
                  Width           =   1200
               End
               Begin VB.TextBox TxtCiapFinal 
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
                  Left            =   1560
                  MaxLength       =   10
                  TabIndex        =   186
                  ToolTipText     =   "Data Final do Calculo do Ciap (Duplo Click para Calcular)"
                  Top             =   885
                  Width           =   1200
               End
               Begin VB.TextBox TxtCiapEscrituracao 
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
                  Left            =   3045
                  MaxLength       =   10
                  TabIndex        =   188
                  ToolTipText     =   "Data do Inicio da Escrituração para efeito de Ciap - Sped Fiscal"
                  Top             =   885
                  Width           =   1200
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  Caption         =   "&Parcela :"
                  Height          =   210
                  Left            =   300
                  TabIndex        =   180
                  Top             =   330
                  Width           =   630
               End
               Begin VB.Label LblCodigo 
                  AutoSize        =   -1  'True
                  Caption         =   "<<<< APENAS 24 ou 48 PARCELAS"
                  ForeColor       =   &H000000FF&
                  Height          =   210
                  Index           =   1
                  Left            =   1650
                  TabIndex        =   182
                  Top             =   390
                  Width           =   2580
               End
               Begin VB.Label LblCiapInicialParcela 
                  AutoSize        =   -1  'True
                  Caption         =   "&Numero da Parcela Inicial :"
                  Height          =   210
                  Left            =   300
                  TabIndex        =   189
                  Top             =   1380
                  Width           =   1890
               End
               Begin VB.Label LblExtemporaneo 
                  Caption         =   "&Crédito Extemporâneo  :"
                  Height          =   450
                  Left            =   300
                  TabIndex        =   191
                  Top             =   1860
                  Width           =   1185
               End
               Begin VB.Label LblExtemporaneoFinal 
                  AutoSize        =   -1  'True
                  Caption         =   "&Final :"
                  Height          =   210
                  Left            =   3045
                  TabIndex        =   194
                  Top             =   1680
                  Width           =   420
               End
               Begin VB.Label LblExtemporaneoInicial 
                  AutoSize        =   -1  'True
                  Caption         =   "&Inicial :"
                  Height          =   210
                  Left            =   1830
                  TabIndex        =   192
                  Top             =   1680
                  Width           =   480
               End
               Begin VB.Label LblCiapEscrituracao 
                  AutoSize        =   -1  'True
                  Caption         =   "&Escrituração :"
                  Height          =   210
                  Left            =   3045
                  TabIndex        =   187
                  Top             =   585
                  Width           =   1005
               End
               Begin VB.Label LblCiapInicial 
                  AutoSize        =   -1  'True
                  Caption         =   "&Inicial :"
                  Height          =   210
                  Left            =   300
                  TabIndex        =   183
                  Top             =   585
                  Width           =   480
               End
               Begin VB.Label LblCiapFinal 
                  AutoSize        =   -1  'True
                  Caption         =   "&Final :"
                  Height          =   210
                  Left            =   1545
                  TabIndex        =   185
                  Top             =   585
                  Width           =   420
               End
            End
            Begin VB.Frame FraCreditoIcms 
               Caption         =   "Crédito Icms"
               Height          =   1665
               Left            =   100
               TabIndex        =   168
               Top             =   350
               Width           =   5745
               Begin VB.TextBox TxtIcmsDifal 
                  Alignment       =   1  'Right Justify
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   4200
                  MaxLength       =   16
                  TabIndex        =   178
                  Top             =   1270
                  Width           =   1400
               End
               Begin VB.TextBox TxtCreditoIcmsDa 
                  Alignment       =   1  'Right Justify
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   100
                  MaxLength       =   16
                  TabIndex        =   176
                  Top             =   1270
                  Width           =   1400
               End
               Begin VB.TextBox TxtCreditoIcmsCt 
                  Alignment       =   1  'Right Justify
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   4200
                  MaxLength       =   16
                  TabIndex        =   174
                  Top             =   650
                  Width           =   1400
               End
               Begin VB.TextBox TxtCreditoIcmsSt 
                  Alignment       =   1  'Right Justify
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   2200
                  MaxLength       =   16
                  TabIndex        =   172
                  Top             =   650
                  Width           =   1400
               End
               Begin VB.TextBox TxtCreditoIcms 
                  Alignment       =   1  'Right Justify
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   100
                  MaxLength       =   16
                  TabIndex        =   170
                  Top             =   650
                  Width           =   1400
               End
               Begin VB.Label LblIcmsDifal 
                  AutoSize        =   -1  'True
                  Caption         =   "&Icms Difal :"
                  Height          =   210
                  Left            =   4200
                  TabIndex        =   177
                  Top             =   970
                  Width           =   780
               End
               Begin VB.Label LblCreditoIcmsDa 
                  AutoSize        =   -1  'True
                  Caption         =   "&Desp.Acess:"
                  Height          =   210
                  Left            =   100
                  TabIndex        =   175
                  Top             =   970
                  Width           =   945
               End
               Begin VB.Label LblCreditoIcmsCt 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conh.Transp/Frete :"
                  Height          =   210
                  Left            =   4200
                  TabIndex        =   173
                  Top             =   345
                  Width           =   1440
               End
               Begin VB.Label LblCreditoIcms 
                  AutoSize        =   -1  'True
                  Caption         =   "&Icms Próprio :"
                  Height          =   210
                  Left            =   100
                  TabIndex        =   169
                  Top             =   350
                  Width           =   975
               End
               Begin VB.Label LblCreditoIcmsSt 
                  AutoSize        =   -1  'True
                  Caption         =   "&Subst.Trib :"
                  Height          =   210
                  Left            =   2200
                  TabIndex        =   171
                  Top             =   350
                  Width           =   825
               End
            End
            Begin VB.TextBox TxtProduto 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1170
               MaxLength       =   7
               TabIndex        =   197
               Top             =   2655
               Width           =   850
            End
            Begin VB.Label LblBaixaChaveNfe 
               AutoSize        =   -1  'True
               Caption         =   "&Chave Nfe Baixa :"
               Height          =   210
               Index           =   1
               Left            =   100
               TabIndex        =   204
               Top             =   3720
               Width           =   1305
            End
            Begin VB.Label LblChaveNfe 
               AutoSize        =   -1  'True
               Caption         =   "&Chave Nfe Aquisição  :"
               Height          =   210
               Index           =   0
               Left            =   100
               TabIndex        =   202
               Top             =   3390
               Width           =   1665
            End
            Begin VB.Label LblVinculo 
               AutoSize        =   -1  'True
               Caption         =   "&Vinculo :"
               Height          =   210
               Left            =   100
               TabIndex        =   199
               Top             =   2955
               Width           =   630
            End
            Begin VB.Label LblVinculoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   285
               Left            =   2415
               TabIndex        =   201
               Top             =   2955
               Width           =   8250
            End
            Begin VB.Label LblProdutoDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   2055
               TabIndex        =   198
               Top             =   2655
               Width           =   8595
            End
            Begin VB.Label LblProduto 
               AutoSize        =   -1  'True
               Caption         =   "&Produto :"
               Height          =   210
               Left            =   100
               TabIndex        =   196
               Top             =   2640
               Width           =   645
            End
         End
         Begin VB.TextBox TxtCreditoIcmsCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -70630
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   127
            Top             =   3680
            Width           =   1300
         End
         Begin VB.TextBox TxtFatorDisp 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -73000
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   162
            ToolTipText     =   "Total (Quantidade/Fator/Percentual)"
            Top             =   3480
            Width           =   1600
         End
         Begin VB.TextBox TxtFatorDistribuido 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -65720
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   164
            ToolTipText     =   "Acumulado  (Quantidade/Fator/Percentual)"
            Top             =   3480
            Width           =   1600
         End
         Begin VB.Frame FraEmpenhoPrincipal 
            Caption         =   "FraEmpenhoPrincipal"
            Height          =   3105
            Left            =   -74600
            TabIndex        =   138
            Top             =   350
            Width           =   10500
            Begin VB.Frame FraEmpenho 
               Caption         =   "FraEmpenho"
               Height          =   2800
               Left            =   100
               TabIndex        =   139
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollEmpenho 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   144
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraEmpenhoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   140
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdEmpenho 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   141
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":0C54
                  End
                  Begin Threed.SSCommand CmdEmpenho 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   142
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":0F6E
                  End
                  Begin Threed.SSCommand CmdEmpenho 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   143
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":10C8
                  End
               End
               Begin VB.Frame FraEmpenhoBase 
                  Caption         =   "FraEmpenhoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   145
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraEmpenhoNavega 
                     Caption         =   "FraEmpenhoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   146
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridEmpenho 
                        Bindings        =   "FrmCafBens.frx":1662
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   147
                        Top             =   250
                        Width           =   13200
                        _ExtentX        =   23283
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
                        ColumnCount     =   7
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Seq"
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
                           DataField       =   "Movimento"
                           Caption         =   "Movimento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "dd/MM/yyyy"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   3
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
                           DataField       =   "Documento"
                           Caption         =   "Documento"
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
                           DataField       =   "Quantidade"
                           Caption         =   "Quantidade"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   "0,000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "CCusto"
                           Caption         =   "C.Custo"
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
                           DataField       =   "Nome"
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
                        BeginProperty Column06 
                           DataField       =   "Observacao"
                           Caption         =   "Observação"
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
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column05 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4004,788
                           EndProperty
                           BeginProperty Column06 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraEmpenhoDados 
                     Caption         =   "                                                                                           FraEmpenhoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   148
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   155
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   154
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   153
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   152
                        ToolTipText     =   "Informe (Quantidade/Fator/Percentual )"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   151
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        TabIndex        =   150
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridEmpenho 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   149
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdEmpenhoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":167A
                  Style           =   1  'Graphical
                  TabIndex        =   156
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEmpenhoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":1F44
                  Style           =   1  'Graphical
                  TabIndex        =   157
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEmpenhoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":280E
                  Style           =   1  'Graphical
                  TabIndex        =   158
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEmpenhoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":30D8
                  Style           =   1  'Graphical
                  TabIndex        =   159
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdEmpenhoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   160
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
         Begin VB.TextBox TxtUfirBaseCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -72960
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   125
            Top             =   3680
            Width           =   1600
         End
         Begin VB.TextBox TxtVrBaseCompl 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   -74600
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   123
            Top             =   3680
            Width           =   1600
         End
         Begin VB.Frame FraFormacaoPrincipal 
            Caption         =   "FraFormacaoPrincipal"
            Height          =   3105
            Left            =   -74600
            TabIndex        =   89
            Top             =   350
            Width           =   10500
            Begin VB.Frame FraFormacao 
               Caption         =   "FraFormacao"
               Height          =   2800
               Left            =   100
               TabIndex        =   90
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollFormacao 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   95
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraFormacaoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   91
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdFormacao 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   92
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":39A2
                  End
                  Begin Threed.SSCommand CmdFormacao 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   93
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":3CBC
                  End
                  Begin Threed.SSCommand CmdFormacao 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   94
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmCafBens.frx":3E16
                  End
               End
               Begin VB.Frame FraFormacaoBase 
                  Caption         =   "FraFormacaoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   96
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraFormacaoNavega 
                     Caption         =   "FraFormacaoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   97
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridFormacao 
                        Bindings        =   "FrmCafBens.frx":43B0
                        Height          =   1425
                        Left            =   100
                        TabIndex        =   98
                        Top             =   255
                        Width           =   21300
                        _ExtentX        =   37571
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
                        ColumnCount     =   17
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Seq"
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
                           DataField       =   "Aquisicao"
                           Caption         =   "Aquisição"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "dd/MM/yyyy"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   3
                           EndProperty
                        EndProperty
                        BeginProperty Column02 
                           DataField       =   "Documento"
                           Caption         =   "Documento"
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
                           DataField       =   "Modelo"
                           Caption         =   "Mod"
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
                           DataField       =   "Serie"
                           Caption         =   "Série"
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
                           DataField       =   "ItemNF"
                           Caption         =   "ItemNF"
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
                        BeginProperty Column06 
                           DataField       =   "ValorAquisicao"
                           Caption         =   "Valor Aquisição"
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
                           DataField       =   "CreditoIcms"
                           Caption         =   "Crédito Icms"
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
                        BeginProperty Column08 
                           DataField       =   "CreditoIcmsSt"
                           Caption         =   "Créd.Icms St"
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
                           DataField       =   "CreditoIcmsCt"
                           Caption         =   "Créd.Icms Ct"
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
                           DataField       =   "CreditoIcmsDa"
                           Caption         =   "Créd.Icms Da"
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
                           DataField       =   "IcmsDifal"
                           Caption         =   "IcmsDifal"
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
                        BeginProperty Column12 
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
                        BeginProperty Column13 
                           DataField       =   "FornecedorNome"
                           Caption         =   "Fornecedor Nome"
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
                        BeginProperty Column14 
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
                        BeginProperty Column15 
                           DataField       =   "Descricao"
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
                        BeginProperty Column16 
                           DataField       =   "ChaveNfe"
                           Caption         =   "ChaveNfe"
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
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   555,024
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1244,976
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column13 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4995,213
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   2
                              ColumnWidth     =   1124,787
                           EndProperty
                           BeginProperty Column15 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   7994,835
                           EndProperty
                           BeginProperty Column16 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4394,835
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraFormacaoDados 
                     Caption         =   "                                                                                           FraFormacaoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   99
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   12
                        Left            =   2700
                        TabIndex        =   112
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   16
                        Left            =   3500
                        MaxLength       =   44
                        TabIndex        =   116
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   15
                        Left            =   3300
                        MaxLength       =   44
                        TabIndex        =   115
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   14
                        Left            =   3100
                        MaxLength       =   50
                        TabIndex        =   114
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   13
                        Left            =   2900
                        MaxLength       =   255
                        TabIndex        =   113
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   9
                        Left            =   2100
                        MaxLength       =   255
                        TabIndex        =   109
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   10
                        Left            =   2300
                        MaxLength       =   50
                        TabIndex        =   110
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   2500
                        MaxLength       =   50
                        TabIndex        =   111
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   8
                        Left            =   1900
                        MaxLength       =   50
                        TabIndex        =   108
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   7
                        Left            =   1700
                        MaxLength       =   50
                        TabIndex        =   107
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   6
                        Left            =   1500
                        MaxLength       =   255
                        TabIndex        =   106
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   5
                        Left            =   1300
                        MaxLength       =   50
                        TabIndex        =   105
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   4
                        Left            =   1100
                        TabIndex        =   104
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   3
                        Left            =   900
                        TabIndex        =   103
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   2
                        Left            =   700
                        TabIndex        =   102
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   1
                        Left            =   500
                        TabIndex        =   101
                        Top             =   0
                        Width           =   200
                     End
                     Begin VB.TextBox TxtGridFormacao 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   0
                        Left            =   300
                        TabIndex        =   100
                        Top             =   0
                        Width           =   200
                     End
                  End
               End
               Begin VB.CommandButton CmdFormacaoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":43C8
                  Style           =   1  'Graphical
                  TabIndex        =   117
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFormacaoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":4C92
                  Style           =   1  'Graphical
                  TabIndex        =   118
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFormacaoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":555C
                  Style           =   1  'Graphical
                  TabIndex        =   119
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFormacaoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmCafBens.frx":5E26
                  Style           =   1  'Graphical
                  TabIndex        =   120
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdFormacaoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   121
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
         Begin VB.Frame FraCadastroPrincipal 
            Height          =   4580
            Left            =   -74900
            TabIndex        =   217
            Top             =   360
            Width           =   11100
            Begin VB.TextBox TxtPlaqueta 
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
               ForeColor       =   &H00004000&
               Height          =   315
               Left            =   6270
               MaxLength       =   10
               TabIndex        =   11
               Top             =   495
               Width           =   1220
            End
            Begin VB.Frame FraDetalhe 
               BorderStyle     =   0  'None
               Height          =   3750
               Left            =   9720
               TabIndex        =   82
               Top             =   2250
               Width           =   7515
               Begin VB.PictureBox CmdLast 
                  BackColor       =   &H00004000&
                  BorderStyle     =   0  'None
                  FillStyle       =   0  'Solid
                  Height          =   280
                  Left            =   4200
                  Picture         =   "FrmCafBens.frx":66F0
                  ScaleHeight     =   285
                  ScaleWidth      =   300
                  TabIndex        =   87
                  ToolTipText     =   "Selecionar Todos"
                  Top             =   3380
                  Width           =   300
               End
               Begin VB.PictureBox CmdPreview 
                  BackColor       =   &H000080FF&
                  BorderStyle     =   0  'None
                  FillStyle       =   0  'Solid
                  Height          =   280
                  Left            =   3600
                  Picture         =   "FrmCafBens.frx":68BA
                  ScaleHeight     =   285
                  ScaleWidth      =   300
                  TabIndex        =   85
                  ToolTipText     =   "Remover Todos da Seleção"
                  Top             =   3380
                  Width           =   300
               End
               Begin VB.PictureBox CmdNext 
                  BackColor       =   &H00404000&
                  BorderStyle     =   0  'None
                  FillStyle       =   0  'Solid
                  Height          =   280
                  Left            =   3900
                  Picture         =   "FrmCafBens.frx":6A84
                  ScaleHeight     =   285
                  ScaleWidth      =   300
                  TabIndex        =   86
                  ToolTipText     =   "Selecionar Todos"
                  Top             =   3380
                  Width           =   300
               End
               Begin VB.PictureBox CmdFirst 
                  BackColor       =   &H000000FF&
                  BorderStyle     =   0  'None
                  FillStyle       =   0  'Solid
                  Height          =   280
                  Left            =   3300
                  Picture         =   "FrmCafBens.frx":6C4E
                  ScaleHeight     =   285
                  ScaleWidth      =   300
                  TabIndex        =   84
                  ToolTipText     =   "Remover Todos da Seleção"
                  Top             =   3380
                  Width           =   300
               End
               Begin Threed.SSCommand CmdImprimir 
                  Height          =   300
                  Index           =   0
                  Left            =   4590
                  TabIndex        =   88
                  ToolTipText     =   "Imprimir"
                  Top             =   3380
                  Width           =   315
                  _Version        =   65536
                  _ExtentX        =   556
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  AutoSize        =   1
                  Picture         =   "FrmCafBens.frx":6E18
               End
               Begin VB.ListBox ListaDetalhe 
                  BackColor       =   &H00C0FFFF&
                  BeginProperty Font 
                     Name            =   "Lucida Console"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   3360
                  Left            =   90
                  TabIndex        =   83
                  Top             =   90
                  Width           =   7455
               End
            End
            Begin VB.OptionButton OptSinal 
               Caption         =   "Option1"
               Height          =   210
               Index           =   1
               Left            =   8685
               TabIndex        =   58
               Top             =   420
               Width           =   200
            End
            Begin VB.OptionButton OptSinal 
               Caption         =   "Option1"
               Height          =   210
               Index           =   0
               Left            =   8685
               TabIndex        =   54
               Top             =   150
               Value           =   -1  'True
               Width           =   200
            End
            Begin VB.CommandButton CmdDetalhe 
               BackColor       =   &H00C0FFFF&
               Caption         =   "&Exibir Detalhes"
               Height          =   795
               Left            =   7650
               Picture         =   "FrmCafBens.frx":6F72
               Style           =   1  'Graphical
               TabIndex        =   79
               Top             =   3600
               Width           =   1575
            End
            Begin VB.TextBox TxtCiap 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   7200
               MaxLength       =   1
               TabIndex        =   35
               ToolTipText     =   "Se marcado será feito controle do CIAP"
               Top             =   2110
               Width           =   300
            End
            Begin VB.TextBox TxtVrUfirBaseDepr 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000018&
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   72
               Top             =   2385
               Width           =   1600
            End
            Begin VB.TextBox TxtFator 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   1260
               TabIndex        =   43
               ToolTipText     =   "Informe Total (Quantidade/Fator/Percentual )"
               Top             =   3000
               Width           =   870
            End
            Begin VB.TextBox TxtContabil 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   6390
               MaxLength       =   1
               TabIndex        =   33
               ToolTipText     =   "Se marcado subirá para o contabilidade (ativo fixo) caso contrario somente pertencerá ao patrimônio  "
               Top             =   2110
               Width           =   300
            End
            Begin VB.TextBox TxtObservacao 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   466
               Left            =   1260
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   46
               ToolTipText     =   "Observações e/ou finalidades do bem"
               Top             =   3500
               Width           =   6240
            End
            Begin VB.TextBox TxtGrupo 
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
               Left            =   1260
               MaxLength       =   7
               TabIndex        =   19
               ToolTipText     =   "Escolha o grupo de ativo que o bem pertence - Especificação mais detalhada  "
               Top             =   1500
               Width           =   810
            End
            Begin VB.TextBox TxtEmpresa 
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
               Left            =   1260
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   3
               ToolTipText     =   "Empresa que o bem será cadastrado  "
               Top             =   210
               Width           =   420
            End
            Begin VB.TextBox TxtClasse 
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
               Left            =   1260
               MaxLength       =   2
               TabIndex        =   6
               ToolTipText     =   "Escolha a classe que o bem pertence    "
               Top             =   510
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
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
               ForeColor       =   &H00004000&
               Height          =   315
               Left            =   5050
               MaxLength       =   10
               TabIndex        =   9
               Top             =   490
               Width           =   1220
            End
            Begin VB.TextBox TxtLocal 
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
               Left            =   1260
               MaxLength       =   2
               TabIndex        =   13
               ToolTipText     =   "Escolha o local do bem  "
               Top             =   900
               Width           =   420
            End
            Begin VB.TextBox TxtCcusto 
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
               Left            =   1260
               MaxLength       =   5
               TabIndex        =   16
               ToolTipText     =   $"FrmCafBens.frx":727C
               Top             =   1200
               Width           =   600
            End
            Begin VB.TextBox TxtFornecedor 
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
               Left            =   1260
               MaxLength       =   7
               TabIndex        =   22
               ToolTipText     =   "Escolha o fornecedor do bem  "
               Top             =   1800
               Width           =   850
            End
            Begin VB.TextBox TxtDocumento 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1260
               MaxLength       =   9
               TabIndex        =   25
               ToolTipText     =   "Numero da nota fiscal de compra    "
               Top             =   2110
               Width           =   1200
            End
            Begin VB.TextBox TxtAquisicao 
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
               Left            =   90
               MaxLength       =   10
               TabIndex        =   48
               ToolTipText     =   "Data de aquisição do bem  "
               Top             =   4230
               Width           =   1200
            End
            Begin VB.TextBox TxtDataBase 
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
               Left            =   1305
               MaxLength       =   10
               TabIndex        =   50
               ToolTipText     =   "Data base das informações atual do bem  "
               Top             =   4230
               Width           =   1200
            End
            Begin VB.TextBox TxtTaxa 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5985
               MaxLength       =   11
               TabIndex        =   41
               ToolTipText     =   "Taxa de depreciação anual do bem - Escolha a taxa clicando [f1] de acordo com o NCM especíifico  "
               Top             =   2420
               Width           =   1215
            End
            Begin VB.TextBox TxtVrOriginal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               MaxLength       =   16
               TabIndex        =   56
               ToolTipText     =   "Valor original do Bem (Valor da Nota Fiscal)"
               Top             =   150
               Width           =   1600
            End
            Begin VB.TextBox TxtVrBase 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               MaxLength       =   16
               TabIndex        =   60
               ToolTipText     =   "Valor atual do bem (Este valor deverá ser o diferente do original quando a data base for diferente da aquisição)"
               Top             =   465
               Width           =   1600
            End
            Begin VB.TextBox TxtVrUfirBase 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000018&
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   70
               Top             =   2085
               Width           =   1600
            End
            Begin VB.TextBox TxtUfirBase 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   74
               Top             =   2745
               Width           =   1600
            End
            Begin VB.TextBox TxtVrCorrecao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   62
               Top             =   780
               Width           =   1600
            End
            Begin VB.TextBox TxtVrDepreciacao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   64
               Top             =   1095
               Width           =   1600
            End
            Begin VB.TextBox TxtUfirDepreciacao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   76
               Top             =   3060
               Width           =   1600
            End
            Begin VB.TextBox TxtVrCorrecaoDepr 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   66
               Top             =   1410
               Width           =   1600
            End
            Begin VB.TextBox TxtVrAtual 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   68
               Top             =   1725
               Width           =   1600
            End
            Begin VB.TextBox TxtUfirAtual 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9345
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   78
               Top             =   3375
               Width           =   1600
            End
            Begin VB.TextBox TxtDescricao 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   466
               Left            =   2130
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   44
               ToolTipText     =   "Descrição do bem  "
               Top             =   3000
               Width           =   5370
            End
            Begin VB.TextBox TxtFornecedorNome 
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
               Left            =   2145
               MaxLength       =   50
               TabIndex        =   23
               Top             =   1800
               Width           =   5355
            End
            Begin VB.TextBox TxtDataBaixa 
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
               Left            =   2805
               MaxLength       =   10
               TabIndex        =   52
               ToolTipText     =   "Data da baixa do bem  "
               Top             =   4230
               Width           =   1200
            End
            Begin Threed.SSCheck ChkEmFormacao 
               Height          =   315
               Left            =   5500
               TabIndex        =   220
               ToolTipText     =   "Marcar para determinar que este bem esta em formação, não finalizado para cálculos  "
               Top             =   4200
               Width           =   2025
               _Version        =   65536
               _ExtentX        =   3572
               _ExtentY        =   556
               _StockProps     =   78
               Caption         =   "Bem em Formação"
               ForeColor       =   8388736
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9.01
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.TextBox TxtEspecie 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2900
               MaxLength       =   2
               TabIndex        =   27
               ToolTipText     =   " Espécie nota fiscal ""NF"" para  Nota avulsa ou ""FE"" para Fiscal eletrônica ou ainda o modelo do documento fiscal [""01"",""55""]    "
               Top             =   2110
               Width           =   450
            End
            Begin VB.TextBox TxtSerie 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   3900
               MaxLength       =   3
               TabIndex        =   29
               ToolTipText     =   "Série da nota fiscal quando houver  "
               Top             =   2110
               Width           =   450
            End
            Begin VB.TextBox TxtClassificacao 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1260
               MaxLength       =   13
               TabIndex        =   37
               ToolTipText     =   "Conta contábil - Classificação contábil da conta de imobilizado  "
               Top             =   2420
               Width           =   1740
            End
            Begin VB.ComboBox TxtArea 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   3750
               TabIndex        =   39
               ToolTipText     =   "Área da empresa onde o bem se encontra  "
               Top             =   2420
               Width           =   585
            End
            Begin Threed.SSCheck ChkCOnferidoOk 
               Height          =   315
               Left            =   5500
               TabIndex        =   219
               ToolTipText     =   "Revisado pelo departamento contábil  - Se marcado confirmado a conferência pelo contador    "
               Top             =   3960
               Width           =   2025
               _Version        =   65536
               _ExtentX        =   3572
               _ExtentY        =   556
               _StockProps     =   78
               Caption         =   "Conferido"
               ForeColor       =   32768
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9.01
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.TextBox TxtItemNf 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   4950
               MaxLength       =   11
               TabIndex        =   31
               ToolTipText     =   "Item da nota fiscal que este bem corresponde na nota de aquisição  "
               Top             =   2110
               Width           =   500
            End
            Begin VB.CommandButton CmdCalc 
               Height          =   285
               Left            =   7230
               Picture         =   "FrmCafBens.frx":731E
               Style           =   1  'Graphical
               TabIndex        =   223
               ToolTipText     =   "Calcular nova taxa de depreciação para bens depreciados parcialmente"
               Top             =   2430
               Width           =   255
            End
            Begin VB.ComboBox TxtBaixaMotivo 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Microsoft Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   4020
               TabIndex        =   221
               ToolTipText     =   "Motivo da baixa do bem  "
               Top             =   4230
               Width           =   585
            End
            Begin VB.Label LblPlaqueta 
               Alignment       =   2  'Center
               BackColor       =   &H0000FFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "PLAQUETA"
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
               Height          =   315
               Left            =   6270
               TabIndex        =   10
               Top             =   210
               Width           =   1215
            End
            Begin VB.Label LblItemNf 
               AutoSize        =   -1  'True
               Caption         =   "&ItemNf :"
               Height          =   210
               Left            =   4410
               TabIndex        =   30
               Top             =   2115
               Width           =   540
            End
            Begin VB.Label LblBaixaMotivo 
               Alignment       =   2  'Center
               BackColor       =   &H000000C0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Motivo"
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   4020
               TabIndex        =   222
               Top             =   4000
               Width           =   585
            End
            Begin VB.Label LblArea 
               AutoSize        =   -1  'True
               Caption         =   "&Área :"
               Height          =   210
               Left            =   3180
               TabIndex        =   38
               Top             =   2420
               Width           =   450
            End
            Begin VB.Label LblClassificacao 
               AutoSize        =   -1  'True
               Caption         =   "&Classificação :"
               Height          =   210
               Left            =   90
               TabIndex        =   36
               Top             =   2400
               Width           =   1065
            End
            Begin VB.Label LblSerie 
               AutoSize        =   -1  'True
               Caption         =   "&Série :"
               Height          =   210
               Left            =   3400
               TabIndex        =   28
               Top             =   2110
               Width           =   465
            End
            Begin VB.Label LblEspecie 
               AutoSize        =   -1  'True
               Caption         =   "&Esp :"
               Height          =   210
               Left            =   2500
               TabIndex        =   26
               Top             =   2115
               Width           =   360
            End
            Begin VB.Label LblDataBaixa 
               Alignment       =   2  'Center
               BackColor       =   &H000000C0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Data Baixa"
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   2805
               TabIndex        =   51
               Top             =   4000
               Width           =   1200
            End
            Begin VB.Label LblDataCalculo 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H80000018&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "01/01/2000"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   330
               Left            =   9345
               TabIndex        =   81
               Top             =   4065
               Width           =   1600
            End
            Begin VB.Label Label5 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H80000002&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ULTIMO CALCULO"
               ForeColor       =   &H00FFFFFF&
               Height          =   240
               Left            =   9345
               TabIndex        =   80
               Top             =   3825
               Width           =   1600
            End
            Begin VB.Label LblCiap 
               AutoSize        =   -1  'True
               Caption         =   "&Ciap :"
               Height          =   210
               Left            =   6720
               TabIndex        =   34
               Top             =   2110
               Width           =   405
            End
            Begin VB.Label LblValorUfirBaseDepr 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Ufir Base Depr.:"
               Height          =   210
               Left            =   7695
               TabIndex        =   71
               Top             =   2385
               Width           =   1380
            End
            Begin VB.Label LblContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Contabil :"
               Height          =   210
               Left            =   5500
               TabIndex        =   32
               Top             =   2110
               Width           =   660
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Observações :"
               Height          =   210
               Left            =   90
               TabIndex        =   45
               Top             =   3500
               Width           =   1080
            End
            Begin VB.Label LblGrupoDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   2085
               TabIndex        =   20
               Top             =   1500
               Width           =   5415
            End
            Begin VB.Label LblGrupo 
               AutoSize        =   -1  'True
               Caption         =   "&Grupo :"
               Height          =   210
               Left            =   90
               TabIndex        =   18
               Top             =   1500
               Width           =   540
            End
            Begin VB.Label LblClasseDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   1680
               TabIndex        =   7
               Top             =   510
               Width           =   3380
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   1680
               TabIndex        =   4
               Top             =   210
               Width           =   3380
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   90
               TabIndex        =   2
               Top             =   240
               Width           =   720
            End
            Begin VB.Label LblClasse 
               AutoSize        =   -1  'True
               Caption         =   "&Classe :"
               Height          =   210
               Left            =   90
               TabIndex        =   5
               Top             =   510
               Width           =   585
            End
            Begin VB.Label LblRegistro 
               Alignment       =   2  'Center
               BackColor       =   &H80000002&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   315
               Left            =   5050
               TabIndex        =   8
               Top             =   210
               Width           =   1215
            End
            Begin VB.Label LblLocal 
               AutoSize        =   -1  'True
               Caption         =   "&Local :"
               Height          =   210
               Left            =   90
               TabIndex        =   12
               Top             =   900
               Width           =   480
            End
            Begin VB.Label LblCcusto 
               AutoSize        =   -1  'True
               Caption         =   "&C.Custo :"
               Height          =   210
               Left            =   90
               TabIndex        =   15
               Top             =   1200
               Width           =   660
            End
            Begin VB.Label LblFornecedor 
               AutoSize        =   -1  'True
               Caption         =   "&Fornecedor :"
               Height          =   210
               Left            =   90
               TabIndex        =   21
               Top             =   1800
               Width           =   930
            End
            Begin VB.Label LblDocumento 
               AutoSize        =   -1  'True
               Caption         =   "&Documento :"
               Height          =   210
               Left            =   90
               TabIndex        =   24
               Top             =   2110
               Width           =   900
            End
            Begin VB.Label LblDescricao 
               AutoSize        =   -1  'True
               Caption         =   "&Descrição :"
               Height          =   210
               Left            =   90
               TabIndex        =   42
               Top             =   3000
               Width           =   825
            End
            Begin VB.Label LblTaxa 
               AutoSize        =   -1  'True
               Caption         =   "&Taxa :"
               Height          =   210
               Left            =   5500
               TabIndex        =   40
               Top             =   2420
               Width           =   450
            End
            Begin VB.Label LblVroriginal 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Original :"
               Height          =   210
               Left            =   7695
               TabIndex        =   53
               Top             =   150
               Width           =   855
            End
            Begin VB.Label LblVrBase 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Base :"
               Height          =   210
               Left            =   7695
               TabIndex        =   57
               Top             =   465
               Width           =   690
            End
            Begin VB.Label LblValorUfirBase 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Ufir Base :"
               Height          =   210
               Left            =   7695
               TabIndex        =   69
               Top             =   2085
               Width           =   990
            End
            Begin VB.Label LblUfirBase 
               AutoSize        =   -1  'True
               Caption         =   "&Qtd.Ufir Base  :"
               Height          =   210
               Left            =   7695
               TabIndex        =   73
               Top             =   2745
               Width           =   1110
            End
            Begin VB.Label LblVrCorrecao 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Correção :"
               Height          =   210
               Left            =   7695
               TabIndex        =   61
               Top             =   780
               Width           =   990
            End
            Begin VB.Label LblVrDepreciacao 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Depreciação :"
               Height          =   210
               Left            =   7695
               TabIndex        =   63
               Top             =   1095
               Width           =   1230
            End
            Begin VB.Label LblUfirDepreciacao 
               AutoSize        =   -1  'True
               Caption         =   "&Qtd.Ufir Depreciação :"
               Height          =   210
               Left            =   7695
               TabIndex        =   75
               Top             =   3060
               Width           =   1605
            End
            Begin VB.Label LblVrCorrecaodepr 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Corr.Depreciação :"
               Height          =   210
               Left            =   7695
               TabIndex        =   65
               Top             =   1410
               Width           =   1590
            End
            Begin VB.Label LblVrAtual 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Atual :"
               Height          =   210
               Left            =   7695
               TabIndex        =   67
               Top             =   1725
               Width           =   690
            End
            Begin VB.Label LblUfirAtual 
               AutoSize        =   -1  'True
               Caption         =   "&Qtd.Ufir Atual:"
               Height          =   210
               Left            =   7695
               TabIndex        =   77
               Top             =   3375
               Width           =   1020
            End
            Begin VB.Label LblLocalDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   1695
               TabIndex        =   14
               Top             =   900
               Width           =   5805
            End
            Begin VB.Label LblCcustoDescricao 
               BackColor       =   &H80000005&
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
               Height          =   285
               Left            =   1875
               TabIndex        =   17
               Top             =   1200
               Width           =   5625
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "+"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF0000&
               Height          =   360
               Left            =   8895
               TabIndex        =   55
               Top             =   130
               Width           =   180
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "-"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   27.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   660
               Left            =   8895
               TabIndex        =   59
               Top             =   150
               Width           =   180
            End
            Begin VB.Label LblAquisicao 
               Alignment       =   2  'Center
               BackColor       =   &H00004000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Aquisição"
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   90
               TabIndex        =   47
               Top             =   4000
               Width           =   1200
            End
            Begin VB.Label LblDataBase 
               Alignment       =   2  'Center
               BackColor       =   &H00800000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Data Base"
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   1305
               TabIndex        =   49
               Top             =   4000
               Width           =   1200
            End
         End
         Begin VB.Label LblIcmsDifalCompl 
            AutoSize        =   -1  'True
            Caption         =   "Icms Difal :"
            Height          =   210
            Left            =   -65430
            TabIndex        =   134
            Top             =   3450
            Width           =   780
         End
         Begin VB.Label LblCreditoIcmsDaCompl 
            AutoSize        =   -1  'True
            Caption         =   "Crédito Icms Da :"
            Height          =   210
            Left            =   -66730
            TabIndex        =   132
            Top             =   3450
            Width           =   1215
         End
         Begin VB.Label LblCreditoIcmsCtCompl 
            AutoSize        =   -1  'True
            Caption         =   "Crédito Icms Ct :"
            Height          =   210
            Left            =   -68030
            TabIndex        =   130
            Top             =   3450
            Width           =   1170
         End
         Begin VB.Label LblCreditoIcmsStCompl 
            AutoSize        =   -1  'True
            Caption         =   "Crédito Icms St :"
            Height          =   210
            Left            =   -69330
            TabIndex        =   128
            Top             =   3450
            Width           =   1170
         End
         Begin VB.Label LblCreditoIcmsCompl 
            AutoSize        =   -1  'True
            Caption         =   "Crédito Icms :"
            Height          =   210
            Left            =   -70630
            TabIndex        =   126
            Top             =   3450
            Width           =   975
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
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
            ForeColor       =   &H00000000&
            Height          =   795
            Index           =   3
            Left            =   -74600
            TabIndex        =   166
            Top             =   4110
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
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
            Height          =   315
            Index           =   2
            Left            =   -74600
            TabIndex        =   165
            Top             =   3810
            Width           =   10500
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Quantidade Original :"
            Height          =   210
            Left            =   -74600
            TabIndex        =   161
            Top             =   3495
            Width           =   1500
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Quantidade Distribuida :"
            Height          =   210
            Left            =   -67500
            TabIndex        =   163
            Top             =   3495
            Width           =   1710
         End
         Begin VB.Label LblUfirBaseCompl 
            AutoSize        =   -1  'True
            Caption         =   "Qtd.Ufir Base  :"
            Height          =   210
            Left            =   -72960
            TabIndex        =   124
            Top             =   3450
            Width           =   1110
         End
         Begin VB.Label LblVrBaseCompl 
            AutoSize        =   -1  'True
            Caption         =   "Vr.Base :"
            Height          =   210
            Left            =   -74600
            TabIndex        =   122
            Top             =   3450
            Width           =   690
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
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
            Height          =   315
            Index           =   0
            Left            =   -74600
            TabIndex        =   136
            Top             =   3990
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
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
            ForeColor       =   &H00000000&
            Height          =   615
            Index           =   1
            Left            =   -74600
            TabIndex        =   137
            Top             =   4290
            Width           =   10500
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   80
         TabIndex        =   206
         Top             =   5150
         Width           =   10700
         _Version        =   65536
         _ExtentX        =   18874
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   207
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafBens.frx":78A8
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   208
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafBens.frx":7FFA
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   209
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
         TabIndex        =   210
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafBens.frx":874C
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   211
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafBens.frx":8E9E
      End
      Begin VB.OptionButton OptClasse 
         Caption         =   "Classe"
         Height          =   195
         Left            =   5535
         TabIndex        =   212
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   7360
         TabIndex        =   213
         Top             =   5220
         Width           =   1000
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10890
         Top             =   5610
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   11
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":95F0
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":990C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":9C28
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":9F44
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":A820
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":AB3C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":AF90
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":B3E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":B700
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":BA1A
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafBens.frx":BB74
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   5760
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label LblMens 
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
         ForeColor       =   &H0000FFFF&
         Height          =   285
         Left            =   80
         TabIndex        =   215
         Top             =   5700
         Width           =   10695
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   214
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
            Key             =   "CmdBaixa"
            Object.ToolTipText     =   "Baixar Bens"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar Bens da Gems"
            ImageIndex      =   11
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
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "&Vr.Base :"
      Height          =   210
      Left            =   0
      TabIndex        =   218
      Top             =   0
      Width           =   690
   End
End
Attribute VB_Name = "FrmCafBens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Dim A
Dim Opcao As String
Dim TblConsDet As Recordset
Dim TblCafBens As Recordset
Dim TblCafBensAux As Recordset
Dim McDet(99) As String
Dim MsDet(99, 240) As String
Dim MsMov As Integer
Dim MsTop As Integer
Dim Lin As Integer
Dim EmpresaBasica As String
Dim TabelaCriada As String
'****************************************************************************************************************************
'************************************************* FORMACAO *****************************************************************
'****************************************************************************************************************************
Dim ColunaFormacaoSel As String
Dim WithEvents TblGridCafBensFormacao As Recordset
Attribute TblGridCafBensFormacao.VB_VarHelpID = -1
Dim CafBensFormacaoTmp_Fornecedor As String
Dim CafBensFormacaoTmp_Produto As String
'****************************************************************************************************************************
'************************************************* EMPENHO ******************************************************************
'****************************************************************************************************************************
Dim ColunaEmpenhoSel As String
Dim WithEvents TblGridCafBensEmpenho As Recordset
Attribute TblGridCafBensEmpenho.VB_VarHelpID = -1
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    FraDetalhe.Left = 50
    FraDetalhe.Top = 790
    FraDetalhe.Visible = False
    '****************************************************************************************************************************
    EmpresaBasica = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CafBensFormacaoTmp"
    IndiceTmp = "Empresa,Registro,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    Set TblGridCafBensFormacao = New Recordset
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CafBensEmpenhoTmp"
    IndiceTmp = "Empresa,Registro,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    Set TblGridCafBensEmpenho = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Max(Data) AS DataBase FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblCons("DataBase")) Then
        Set TblCons = Nothing
        SQL = "SELECT Min(DataBase) AS DataBase FROM CafBens " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " NOT EXISTS (SELECT 1 " + Chr(13)
        SQL = SQL + "             FROM CafBensCalc" + Chr(13)
        SQL = SQL + "             WHERE CafBensCalc.Empresa = CafBens.Empresa" + Chr(13)
        SQL = SQL + "             AND TO_CHAR(DataBase,'MM/RRRR') = CafBensCalc.MesAno)" + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " Empresa = " + MSqlStr(EmpresaBasica)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblCons("DataBase"))) Then UltimoMes = Format(CDate("01/" + Format(CDate(TblCons("DataBase")), "MM/YYYY")) - 1, "MM/YYYY")
    Else
        UltimoMes = Format(CDate(TblCons("DataBase")), "MM/YYYY")
    End If
    LblMens = "ULT.MÊS CALCULADO : " + UltimoMes
    Set TblCons = Nothing
    '****************************************************************************************************************************
    MesAnterior = Format(CDate("01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")) - 1, "MM/YYYY")
    MesAtual = Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAnterior)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAnterior, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        FrmCafUfir.Show
        Unload Me
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAnterior = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAnteriorDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAtual)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Me.Hide
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAtual, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Unload Me
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAtual = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAtualDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMens = LblMens + "  UFIR PARA : " + MesAnterior + VrUfirMesAnterior + "   " + VrUfirMesAnteriorDepr + "          "
    LblMens = LblMens + "  UFIR PARA : " + MesAtual + VrUfirMesAtual + "   " + VrUfirMesAtualDepr
    '****************************************************************************************************************************
    AjustarCalculos
    '****************************************************************************************************************************
    TxtArea.AddItem (" 1   Operacional")
    TxtArea.AddItem (" 2   Administrativa")
    TxtArea.AddItem (" 3   Produtiva")
    TxtArea.AddItem (" 4   Apoio a Produção")
    TxtArea.AddItem (" 5   Administrativa Industrial")
    '****************************************************************************************************************************
    TxtBaixaMotivo.AddItem (" 1   Alienação ou transferencia")
    TxtBaixaMotivo.AddItem (" 2   Perecimento, Extravio ou Deterioração")
    TxtBaixaMotivo.AddItem (" 3   Baixa normal por venda")
    TxtBaixaMotivo.AddItem (" 4   Outras Saidas")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub AjustarCalculos()
    If Format(Date, "MM/YY") = "09/06" Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "UPDATE CafBensCalc  SET" + Chr(13)
        SQL = SQL + "VrMesAquisicao = VrAnteriorBase," + Chr(13)
        SQL = SQL + "UfirMesAquisicao = UfirAnteriorBase" + Chr(13)
        SQL = SQL + "WHERE" + Chr(13)
        SQL = SQL + "(Empresa,Registro,MesAno) IN (" + Chr(13)
        SQL = SQL + "                            SELECT" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Empresa," + Chr(13)
        SQL = SQL + "                            CafBensCalc.Registro," + Chr(13)
        SQL = SQL + "                            CafBensCalc.MesAno" + Chr(13)
        SQL = SQL + "                            FROM" + Chr(13)
        SQL = SQL + "                            CafBensCalc ,CafBens" + Chr(13)
        SQL = SQL + "                            WHERE" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Empresa = CafBens.Empresa" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Registro = CafBens.Registro" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.MesAno = To_Char(CafBens.DataBase,'MM/RRRR')" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.VrAnteriorBase<>0" + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE   CafBensCalc  SET" + Chr(13)
        SQL = SQL + "VrAnteriorBase = 0," + Chr(13)
        SQL = SQL + "UfirAnteriorBase = 0" + Chr(13)
        SQL = SQL + "WHERE" + Chr(13)
        SQL = SQL + "(Empresa,Registro,MesAno) IN (" + Chr(13)
        SQL = SQL + "                            SELECT" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Empresa," + Chr(13)
        SQL = SQL + "                            CafBensCalc.Registro," + Chr(13)
        SQL = SQL + "                            CafBensCalc.MesAno" + Chr(13)
        SQL = SQL + "                            FROM" + Chr(13)
        SQL = SQL + "                            CafBensCalc ,CafBens" + Chr(13)
        SQL = SQL + "                            WHERE" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Empresa = CafBens.Empresa" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.Registro = CafBens.Registro" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.MesAno = To_Char(CafBens.DataBase,'MM/RRRR')" + Chr(13)
        SQL = SQL + "                            AND" + Chr(13)
        SQL = SQL + "                            CafBensCalc.VrAnteriorBase<>0" + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Bens-Patrimônio"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub

Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Bens-Patrimônio"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '*****************************************************************************************************************************
   'HELP
    '*****************************************************************************************************************************
    Arq = "F:\Integrado\" + CaminhoOracle + "\Help\" + Mid(Me.Name, 4) + ".Pdf"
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
    '*****************************************************************************************************************************
    Desativa_Campos
    '*****************************************************************************************************************************
    '********************************************* BOTOES ************************************************************************
    '*****************************************************************************************************************************
    If EmpresaBasica <= "50" Then
        Formulario = UCase("CafBens")
    Else
        Formulario = UCase("CafBens51")
    End If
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
    Botao(8) = "Baixas":             BotaoOk(8) = 8
    Botao(9) = "Importar":           BotaoOk(9) = 9
    '*****************************************************************************************************************************
    BotaoMax = "09"
    '*****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES **************************************************************
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(Formulario)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr(BotaoMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + MSqlStr(Formulario)
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + Formulario + "." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(Formulario)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(Formulario) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(Val(BotaoMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(Formulario)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(Formulario) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(BotaoMax)
        TlbOpcoes.Buttons(BotaoOk(A)).Enabled = True
        If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then TlbOpcoes.Buttons(BotaoOk(A)).Visible = False
    Next A
    TlbOpcoes.Buttons(A + 1).Enabled = True
    '*****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptClasse.Visible = False
    OptRegistro.Visible = False
    OptClasse.Value = False
    OptRegistro.Value = False
    Limpa_Campos
    Desativa_Campos
    '*****************************************************************************************************************************
    Dim InclusaoManual                                                              As Boolean
    '*****************************************************************************************************************************
    InclusaoManual = TlbOpcoes.Buttons(BotaoOk(1)).Visible
    '*****************************************************************************************************************************
    SQL = "SELECT InclusaoManual FROM CafCadEmpresa " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MNull(TblCons("InclusaoManual")) = "X" Then
        TlbOpcoes.Buttons(BotaoOk(1)).Visible = InclusaoManual
    Else
        TlbOpcoes.Buttons(BotaoOk(1)).Visible = False
    End If
    '*****************************************************************************************************************************
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(8).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtEmpresa.Enabled = True
    TxtClasse.Enabled = True
    TxtRegistro.Enabled = True
    If Opcao = "B" Then
        TxtDataBaixa.Enabled = True
        TxtBaixaChaveNfe.Enabled = True
        TxtBaixaMotivo.Enabled = True
    Else
        TxtPlaqueta.Enabled = True
        TxtLocal.Enabled = True
        TxtCcusto.Enabled = True
        TxtGrupo.Enabled = True
        TxtFornecedor.Enabled = True
        TxtFornecedorNome.Enabled = True
        TxtDocumento.Enabled = True
        TxtEspecie.Enabled = True
        TxtSerie.Enabled = True
        TxtItemNf.Enabled = True
        TxtGridFormacao(Index).Enabled = True
        TxtClassificacao.Enabled = True
        TxtArea.Enabled = True
        TxtContabil.Enabled = True
        TxtCiap.Enabled = True
        ChkEmFormacao.Enabled = True
        ChkCOnferidoOk.Enabled = True
        TxtDescricao.Enabled = True
        TxtObservacao.Enabled = True
        TxtAquisicao.Enabled = True
        TxtDataBase.Enabled = True
        TxtTaxa.Enabled = True
        TxtFator.Enabled = True
        TxtVrOriginal.Enabled = True
        TxtVrBase.Enabled = True
        TxtVrUfirBase.Enabled = True
        TxtVrUfirBaseDepr.Enabled = True
        TxtUfirBase.Enabled = True
        TxtVrCorrecao.Enabled = True
        TxtVrDepreciacao.Enabled = True
        TxtUfirDepreciacao.Enabled = True
        TxtVrCorrecaoDepr.Enabled = True
        TxtVrAtual.Enabled = True
        TxtUfirAtual.Enabled = True
        TxtCreditoIcms.Enabled = True
        TxtCreditoIcmsSt.Enabled = True
        TxtCreditoIcmsCt.Enabled = True
        TxtCreditoIcmsDa.Enabled = True
        TxtIcmsDifal.Enabled = True
        TxtCiapInicial.Enabled = True
        TxtCiapFinal.Enabled = True
        TxtExtemporaneoInicial.Enabled = True
        TxtExtemporaneoFinal.Enabled = True
        TxtCiapEscrituracao.Enabled = True
        TxtCiapInicialParcela.Enabled = True
        TxtParcela.Enabled = True
        TxtProduto.Enabled = True
        TxtVinculo.Enabled = True
        TxtChaveNfe.Enabled = True
        TxtBaixaChaveNfe.Enabled = True
    End If
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtClasse.Enabled = False
    TxtRegistro.Enabled = False
    TxtPlaqueta.Enabled = False
    TxtLocal.Enabled = False
    TxtCcusto.Enabled = False
    TxtGrupo.Enabled = False
    TxtFornecedor.Enabled = False
    TxtFornecedorNome.Enabled = False
    TxtDocumento.Enabled = False
    TxtEspecie.Enabled = False
    TxtSerie.Enabled = False
    TxtItemNf.Enabled = False
    TxtChaveNfe.Enabled = False
    TxtBaixaChaveNfe.Enabled = False
    TxtClassificacao.Enabled = False
    TxtArea.Enabled = False
    TxtBaixaMotivo.Enabled = False
    TxtContabil.Enabled = False
    TxtCiap.Enabled = False
    ChkEmFormacao.Enabled = False
    ChkCOnferidoOk.Enabled = False
    TxtDescricao.Enabled = False
    TxtObservacao.Enabled = False
    TxtAquisicao.Enabled = False
    TxtDataBase.Enabled = False
    TxtDataBaixa.Enabled = False
    TxtTaxa.Enabled = False
    TxtFator.Enabled = False
    TxtVrOriginal.Enabled = False
    TxtVrBase.Enabled = False
    TxtVrUfirBase.Enabled = False
    TxtVrUfirBaseDepr.Enabled = False
    TxtUfirBase.Enabled = False
    TxtVrCorrecao.Enabled = False
    TxtVrDepreciacao.Enabled = False
    TxtUfirDepreciacao.Enabled = False
    TxtVrCorrecaoDepr.Enabled = False
    TxtVrAtual.Enabled = False
    TxtUfirAtual.Enabled = False
    TxtCreditoIcms.Enabled = False
    TxtCreditoIcmsSt.Enabled = False
    TxtCreditoIcmsCt.Enabled = False
    TxtCreditoIcmsDa.Enabled = False
    TxtIcmsDifal.Enabled = False
    TxtCiapInicial.Enabled = False
    TxtCiapFinal.Enabled = False
    TxtExtemporaneoInicial.Enabled = False
    TxtExtemporaneoFinal.Enabled = False
    TxtCiapEscrituracao.Enabled = False
    TxtCiapInicialParcela.Enabled = False
    TxtParcela.Enabled = False
    TxtProduto.Enabled = False
    TxtVinculo.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If Opcao = "A" Then
        ClasseAnterior = TxtClasse
    End If
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCafBens("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(TblCafBens("Registro"))
    Set TblCafBensAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCafBensAux("Empresa"))) Then TxtEmpresa = TblCafBensAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblCafBensAux("Classe"))) Then TxtClasse = TblCafBensAux("Classe") Else TxtClasse = ""
    If Not (IsNull(TblCafBensAux("Registro"))) Then TxtRegistro = TblCafBensAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblCafBensAux("Plaqueta"))) Then TxtPlaqueta = TblCafBensAux("Plaqueta") Else TxtPlaqueta = ""
    If Not (IsNull(TblCafBensAux("Local"))) Then TxtLocal = TblCafBensAux("Local") Else TxtLocal = ""
    If Not (IsNull(TblCafBensAux("Ccusto"))) Then TxtCcusto = TblCafBensAux("Ccusto") Else TxtCcusto = ""
    If Not (IsNull(TblCafBensAux("Grupo"))) Then TxtGrupo = TblCafBensAux("Grupo") Else TxtGrupo = ""
    If Not (IsNull(TblCafBensAux("Fornecedor"))) Then TxtFornecedor = TblCafBensAux("Fornecedor") Else TxtFornecedor = ""
    If Not (IsNull(TblCafBensAux("FornecedorNome"))) Then TxtFornecedorNome = TblCafBensAux("FornecedorNome") Else TxtFornecedorNome = ""
    If Not (IsNull(TblCafBensAux("Documento"))) Then TxtDocumento = TblCafBensAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCafBensAux("Especie"))) Then TxtEspecie = TblCafBensAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCafBensAux("Serie"))) Then TxtSerie = TblCafBensAux("Serie") Else TxtSerie = ""
    If Not (IsNull(TblCafBensAux("ItemNf"))) Then TxtItemNf = TblCafBensAux("ItemNf") Else TxtItemNf = ""
    If Not (IsNull(TblCafBensAux("ChaveNfe"))) Then TxtChaveNfe = TblCafBensAux("ChaveNfe") Else TxtChaveNfe = ""
    If Not (IsNull(TblCafBensAux("BaixaChaveNfe"))) Then TxtBaixaChaveNfe = TblCafBensAux("BaixaChaveNfe") Else TxtBaixaChaveNfe = ""
    If Not (IsNull(TblCafBensAux("Classificacao"))) Then TxtClassificacao = TblCafBensAux("Classificacao") Else TxtClassificacao = ""
    If Not (IsNull(TblCafBensAux("Area"))) Then TxtArea = TblCafBensAux("Area") Else TxtArea = ""
    If Not (IsNull(TblCafBensAux("BaixaMotivo"))) Then TxtBaixaMotivo = TblCafBensAux("BaixaMotivo") Else TxtBaixaMotivo = ""
    If Not (IsNull(TblCafBensAux("Contabil"))) Then TxtContabil = TblCafBensAux("Contabil") Else TxtContabil = ""
    If Not (IsNull(TblCafBensAux("Ciap"))) Then TxtCiap = TblCafBensAux("Ciap") Else TxtCiap = ""
    If Not (IsNull(TblCafBensAux("EmFormacao"))) Then ChkEmFormacao.Value = True Else ChkEmFormacao.Value = False
    If Not (IsNull(TblCafBensAux("ConferidoOk"))) Then ChkCOnferidoOk.Value = True Else ChkCOnferidoOk.Value = False
    If Not (IsNull(TblCafBensAux("Descricao"))) Then TxtDescricao = TblCafBensAux("Descricao") Else TxtDescricao = ""
    If Not (IsNull(TblCafBensAux("Observacao"))) Then TxtObservacao = TblCafBensAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblCafBensAux("Aquisicao"))) Then TxtAquisicao = TblCafBensAux("Aquisicao") Else TxtAquisicao = ""
    If Not (IsNull(TblCafBensAux("DataBase"))) Then TxtDataBase = TblCafBensAux("DataBase") Else TxtDataBase = ""
    If Not (IsNull(TblCafBensAux("DataBaixa"))) Then TxtDataBaixa = TblCafBensAux("DataBaixa") Else TxtDataBaixa = ""
    If Not (IsNull(TblCafBensAux("Taxa"))) Then MascTip = "999#,######": MascCpo = TblCafBensAux("Taxa"): Mascara: TxtTaxa = MascRet
    If Not (IsNull(TblCafBensAux("Fator"))) Then TxtFator = TblCafBensAux("Fator") Else TxtFator = ""
    If Not (IsNull(TblCafBensAux("VrOriginal"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrOriginal"): Mascara: TxtVrOriginal = MascRet
    If Not (IsNull(TblCafBensAux("VrBase"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrBase"): Mascara: TxtVrBase = MascRet
    If Not (IsNull(TblCafBensAux("VrUfirBase"))) Then MascTip = "999999999#,####": MascCpo = TblCafBensAux("VrUfirBase"): Mascara: TxtVrUfirBase = MascRet
    If Not (IsNull(TblCafBensAux("VrUfirBaseDepr"))) Then MascTip = "999999999#,####": MascCpo = TblCafBensAux("VrUfirBaseDepr"): Mascara: TxtVrUfirBaseDepr = MascRet
    If Not (IsNull(TblCafBensAux("UfirBase"))) Then MascTip = "9999999999#,####": MascCpo = TblCafBensAux("UfirBase"): Mascara: TxtUfirBase = MascRet
    If Not (IsNull(TblCafBensAux("VrCorrecao"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrCorrecao"): Mascara: TxtVrCorrecao = MascRet
    If Not (IsNull(TblCafBensAux("VrDepreciacao"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrDepreciacao"): Mascara: TxtVrDepreciacao = MascRet
    If Not (IsNull(TblCafBensAux("UfirDepreciacao"))) Then MascTip = "9999999999#,####": MascCpo = TblCafBensAux("UfirDepreciacao"): Mascara: TxtUfirDepreciacao = MascRet
    If Not (IsNull(TblCafBensAux("VrCorrecaodepr"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrCorrecaodepr"): Mascara: TxtVrCorrecaoDepr = MascRet
    If Not (IsNull(TblCafBensAux("VrAtual"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("VrAtual"): Mascara: TxtVrAtual = MascRet
    If Not (IsNull(TblCafBensAux("UfirAtual"))) Then MascTip = "9999999999#,####": MascCpo = TblCafBensAux("UfirAtual"): Mascara: TxtUfirAtual = MascRet
    If Not (IsNull(TblCafBensAux("DataCalculo"))) Then LblDataCalculo.Caption = TblCafBensAux("DataCalculo") Else LblDataCalculo.Caption = ""
    If Not (IsNull(TblCafBensAux("CreditoIcms"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("CreditoIcms"): Mascara: TxtCreditoIcms = MascRet
    If Not (IsNull(TblCafBensAux("CreditoIcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("CreditoIcmsSt"): Mascara: TxtCreditoIcmsSt = MascRet
    If Not (IsNull(TblCafBensAux("CreditoIcmsCt"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("CreditoIcmsCt"): Mascara: TxtCreditoIcmsCt = MascRet
    If Not (IsNull(TblCafBensAux("CreditoIcmsDa"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("CreditoIcmsDa"): Mascara: TxtCreditoIcmsDa = MascRet
    If Not (IsNull(TblCafBensAux("IcmsDifal"))) Then MascTip = "999999999999#,##": MascCpo = TblCafBensAux("IcmsDifal"): Mascara: TxtIcmsDifal = MascRet
    If Not (IsNull(TblCafBensAux("CiapInicial"))) Then TxtCiapInicial = TblCafBensAux("CiapInicial") Else TxtCiapInicial = ""
    If Not (IsNull(TblCafBensAux("CiapFinal"))) Then TxtCiapFinal = TblCafBensAux("CiapFinal") Else TxtCiapFinal = ""
    If Not (IsNull(TblCafBensAux("ExtemporaneoInicial"))) Then TxtExtemporaneoInicial = TblCafBensAux("ExtemporaneoInicial") Else TxtExtemporaneoInicial = ""
    If Not (IsNull(TblCafBensAux("ExtemporaneoFinal"))) Then TxtExtemporaneoFinal = TblCafBensAux("ExtemporaneoFinal") Else TxtExtemporaneoFinal = ""
    If Not (IsNull(TblCafBensAux("CiapEscrituracao"))) Then TxtCiapEscrituracao = TblCafBensAux("CiapEscrituracao") Else TxtCiapEscrituracao = ""
    If Not (IsNull(TblCafBensAux("CiapInicialParcela"))) Then TxtCiapInicialParcela = TblCafBensAux("CiapInicialParcela") Else TxtCiapInicialParcela = ""
    If Not (IsNull(TblCafBensAux("Parcela"))) Then TxtParcela = TblCafBensAux("Parcela") Else TxtParcela = ""
    If Not (IsNull(TblCafBensAux("Produto"))) Then TxtProduto = TblCafBensAux("Produto") Else TxtProduto = ""
    If Not (IsNull(TblCafBensAux("Vinculo"))) Then TxtVinculo = TblCafBensAux("Vinculo") Else TxtVinculo = TxtRegistro
    If Opcao = "A" Then
        If ClasseAnterior <> "" Then TxtClasse = ClasseAnterior
    End If
    DescricaoEmpresa
    DescricaoClasse
    DescricaoLocal
    DescricaoCcusto
    DescricaoGrupo
    DescricaoFornecedor
    DescricaoProduto
    DescricaoVinculo
    If MVal(TxtVrBase) < 0 Then
        OptSinal(1) = True
        DoEvents
    Else
        OptSinal(0) = True
        DoEvents
    End If
    CalcularSinal
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayFormacao
    DisplayEmpenho
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TxtDocumento.Locked = False
    TxtEspecie.Locked = False
    TxtSerie.Locked = False
    TxtAquisicao.Locked = False
    '****************************************************************************************************************************
    If InStr(TxtObservacao, "GERADO BASE GEMS") <> 0 Then
        TxtDocumento.Locked = True
        TxtEspecie.Locked = True
        TxtSerie.Locked = True
        TxtAquisicao.Locked = True
    End If
    '****************************************************************************************************************************
    If MNull(TxtCiap) <> "" And MVal(TxtCiapInicialParcela) = 0 Then
       MsgBox "Campos Referente a" + Chr(13) + "  parcelas dos CIAP" + Chr(13) + Chr(13) + "NÃO PREENCHIDOS ...", vbInformation, "Atenção ! ! !"
    End If
    '****************************************************************************************************************************
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CafBensFormacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CafBensFormacaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM CafBensFormacao " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraFormacaoDados.Enabled = True
    Else
        FraFormacaoDados.Enabled = False
    End If
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CafBensEmpenhoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO CafBensEmpenhoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM CafBensEmpenho " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraEmpenhoDados.Enabled = True
    Else
        FraEmpenhoDados.Enabled = False
    End If
End Sub
Private Sub OptSinal_Click(Index As Integer)
    CalcularSinal
End Sub
Private Sub CalcularSinal()
    If TxtRegistro = "" Then Exit Sub
    If OptSinal(0) = True Then
        TxtVrOriginal = Replace(TxtVrOriginal, "-", "")
        TxtVrBase = Replace(TxtVrBase, "-", "")
        TxtUfirBase = Replace(TxtUfirBase, "-", "")
        TxtVrCorrecao = Replace(TxtVrCorrecao, "-", "")
        TxtVrDepreciacao = Replace(TxtVrDepreciacao, "-", "")
        TxtUfirDepreciacao = Replace(TxtUfirDepreciacao, "-", "")
        TxtVrCorrecaoDepr = Replace(TxtVrCorrecaoDepr, "-", "")
        TxtVrAtual = Replace(TxtVrAtual, "-", "")
        TxtUfirAtual = Replace(TxtUfirAtual, "-", "")
    End If
    If OptSinal(1) = True Then
        TxtVrOriginal = "-" + Trim(Replace(TxtVrOriginal, "-", ""))
        TxtVrBase = "-" + Trim(Replace(TxtVrBase, "-", ""))
        TxtUfirBase = "-" + Trim(Replace(TxtUfirBase, "-", ""))
        TxtVrCorrecao = "-" + Trim(Replace(TxtVrCorrecao, "-", ""))
        TxtVrDepreciacao = "-" + Trim(Replace(TxtVrDepreciacao, "-", ""))
        TxtUfirDepreciacao = "-" + Trim(Replace(TxtUfirDepreciacao, "-", ""))
        TxtVrCorrecaoDepr = "-" + Trim(Replace(TxtVrCorrecaoDepr, "-", ""))
        TxtVrAtual = "-" + Trim(Replace(TxtVrAtual, "-", ""))
        TxtUfirAtual = "-" + Trim(Replace(TxtUfirAtual, "-", ""))
    End If
End Sub
Private Sub CalcularSaldo()
        If MVal(TxtVrOriginal) <> 0 And MVal(TxtVrBase) = 0 And Aquisicao = DataBase Then TxtVrBase = TxtVrOriginal
        If MVal(TxtVrUfirBase) = 0 Then
            MsgBox "VALOR DA UFIR BASE DA DATA NÃO EXISTE OU ZERADA !!!", vbCritical, "Atenção ! ! !"
            Exit Sub
        End If
'        If MVal(TxtVrUfirBaseDepr) = 0 Then
'            MsgBox "VALOR DA UFIR DA DEPRECIAÇÃO DA DATA NÃO EXISTE OU ZERADA !!!", vbCritical, "Atenção ! ! !"
'            Exit Sub
'        End If
        VrAtual = MVal(TxtVrBase) + MVal(TxtVrCorrecao) - MVal(TxtVrDepreciacao) - MVal(TxtVrCorrecaoDepr)
        TxtVrAtual = MFormat(VrAtual, "999999999999#,##")
        TxtUfirBase = MFormat(MVal(MVal(TxtVrBase) / MVal(TxtVrUfirBase)), "9999999999#,####")
        If MVal(TxtVrUfirBaseDepr) <> 0 Then
            TxtUfirDepreciacao = MFormat(MVal(MVal(TxtVrDepreciacao) / MVal(TxtVrUfirBaseDepr)), "9999999999#,####")
        Else
            TxtUfirDepreciacao = MFormat(0, "9999999999#,####")
        End If
        UfirAtual = MVal(TxtUfirBase) - MVal(TxtUfirDepreciacao)
        TxtUfirAtual = MFormat(UfirAtual, "9999999999#,####")
End Sub
Private Sub CmdDetalhe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdDetalhe_Click()
    If TxtRegistro = "" Then Exit Sub
    ListaDetalhe.Clear
    If FraDetalhe.Visible = True Then
        FraDetalhe.Visible = False
        CmdDetalhe.Caption = "&Exibir Detalhes"
        Set TblConsDet = Nothing
        Exit Sub
    End If
    Lin = 0
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "MESANO":            MsDet(Lin, 0) = " | VALOR  Mes/ANO |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "VRANTERIORBASE":    MsDet(Lin, 0) = " | ANTERIOR SALDO |"
    Lin = Lin + 1: McDet(Lin) = "VRANTERIORCORR":    MsDet(Lin, 0) = " | ANTERIOR CORR  |"
    Lin = Lin + 1: McDet(Lin) = "VRANTERIORDEPR":    MsDet(Lin, 0) = " | ANTERIOR DEPR  |"
    Lin = Lin + 1: McDet(Lin) = "VRANTERIORCDEPR":   MsDet(Lin, 0) = " | ANTERIOR C.DEPR|"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "VRMESAQUISICAO":    MsDet(Lin, 0) = " | Mes AQUISICAO  |"
    Lin = Lin + 1: McDet(Lin) = "VRMESBAIXA":        MsDet(Lin, 0) = " | Mes BAIXA      |"
    Lin = Lin + 1: McDet(Lin) = "VRMESBAIXADEPR":    MsDet(Lin, 0) = " | Mes BAIXA DEPR |"
    Lin = Lin + 1: McDet(Lin) = "VRMESCORR":         MsDet(Lin, 0) = " | Mes CORR       |"
    Lin = Lin + 1: McDet(Lin) = "VRMESDEPR":         MsDet(Lin, 0) = " | Mes DEPR       |"
    Lin = Lin + 1: McDet(Lin) = "VRMESCDEPR":        MsDet(Lin, 0) = " | Mes C.DEPR     |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "VRATUALBASE":       MsDet(Lin, 0) = " | ATUAL SALDO    |"
    Lin = Lin + 1: McDet(Lin) = "VRATUALCORR":       MsDet(Lin, 0) = " | ATUAL CORR     |"
    Lin = Lin + 1: McDet(Lin) = "VRATUALDEPR":       MsDet(Lin, 0) = " | ATUAL DEPR     |"
    Lin = Lin + 1: McDet(Lin) = "VRAtualCDepr":      MsDet(Lin, 0) = " | ATUAL C.DEPR   |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = "                   "
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "MESANO":            MsDet(Lin, 0) = " | UFIR   Mes/ANO |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "UFIRANTERIORBASE":  MsDet(Lin, 0) = " | ANTERIOR SALDO |"
    Lin = Lin + 1: McDet(Lin) = "UFIRANTERIORCORR":  MsDet(Lin, 0) = " | ANTERIOR CORR  |"
    Lin = Lin + 1: McDet(Lin) = "UFIRANTERIORDEPR":  MsDet(Lin, 0) = " | ANTERIOR DEPR  |"
    Lin = Lin + 1: McDet(Lin) = "UFIRANTERIORCDEPR": MsDet(Lin, 0) = " | ANTERIOR C.DEPR|"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESAQUISICAO":  MsDet(Lin, 0) = " | Mes AQUISICAO  |"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESBAIXA":      MsDet(Lin, 0) = " | Mes BAIXA      |"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESBAIXADEPR":  MsDet(Lin, 0) = " | Mes BAIXA DEPR |"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESCORR":       MsDet(Lin, 0) = " | Mes CORR       |"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESDEPR":       MsDet(Lin, 0) = " | Mes DEPR       |"
    Lin = Lin + 1: McDet(Lin) = "UFIRMESCDEPR":      MsDet(Lin, 0) = " | Mes C.DEPR     |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    Lin = Lin + 1: McDet(Lin) = "UFIRATUALBASE":     MsDet(Lin, 0) = " | ATUAL SALDO    |"
    Lin = Lin + 1: McDet(Lin) = "UFIRATUALCORR":     MsDet(Lin, 0) = " | ATUAL CORR     |"
    Lin = Lin + 1: McDet(Lin) = "UFIRATUALDEPR":     MsDet(Lin, 0) = " | ATUAL DEPR     |"
    Lin = Lin + 1: McDet(Lin) = "UFIRAtualCDepr":    MsDet(Lin, 0) = " | ATUAL C.DEPR   |"
    Lin = Lin + 1: McDet(Lin) = "":                  MsDet(Lin, 0) = " +----------------+"
    MsDet(Lin + 1, 0) = "                   "
    MsDet(Lin + 2, 0) = " +----------------+"
    MsDet(Lin + 3, 0) = " | VALORES DA UFIR|"
    MsDet(Lin + 4, 0) = " +----------------+"
    MsDet(Lin + 5, 0) = " | CORREÇÃO       |"
    MsDet(Lin + 6, 0) = " | DEPRECIAÇÃO    |"
    MsDet(Lin + 7, 0) = " +----------------+"
    CmdDetalhe.Caption = "&Suprimir Detalhes"
    FraDetalhe.Visible = True
    SQL = "SELECT * FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   Registro  =  " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " ORDER BY SUBSTR(MesAno,4,4),SUBSTR(MesAno,1,2)"
    Set TblConsDet = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDet.EOF) Then CmdFirst_Click
End Sub
Private Sub CmdFirst_Click()
    On Error GoTo 1000
    TblConsDet.MoveFirst
    DispDet
    TblConsDet.MoveFirst
1000
    Exit Sub
End Sub
Private Sub CmdPreview_Click()
    On Error GoTo 1000
    If TblConsDet.BOF Then
        TblConsDet.MoveFirst
    Else
        TblConsDet.MovePrevious
        If TblConsDet.BOF Then
            TblConsDet.MoveFirst
            Exit Sub
        End If
    End If
    DispDet
    For A = 1 To MsMov
        TblConsDet.MovePrevious
        If TblConsDet.BOF Then
            TblConsDet.MoveFirst
            Exit Sub
        End If
    Next A
1000
    Exit Sub
End Sub
Private Sub CmdNext_Click()
    On Error GoTo 1000
    If TblConsDet.EOF Then
        TblConsDet.MoveLast
    Else
        TblConsDet.MoveNext
        If TblConsDet.EOF Then
            TblConsDet.MoveLast
            Exit Sub
        End If
    End If
    DispDet
    For A = 1 To MsMov
        TblConsDet.MovePrevious
        If TblConsDet.BOF Then
            TblConsDet.MoveFirst
            Exit Sub
        End If
    Next A
1000
    Exit Sub
End Sub
Private Sub CmdLast_Click()
    On Error GoTo 1000
    TblConsDet.MoveLast
    DispDet
    TblConsDet.MoveLast
1000
    Exit Sub
End Sub
Private Sub CmdImprimir_Click(Index As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error GoTo 1000
    TblConsDet.MoveFirst
1000
    On Error GoTo 0
    For C = 1 To 240
        For L = 1 To Lin + 7
            If Mid(MsDet(L, 0), 2, 1) = "+" Then
                MsDet(L, C) = "---------------+"
                GoTo 2000
            End If
            If Mid(MsDet(L, 0), 2, 1) = "|" Then
                MsDet(L, C) = "               |"
                GoTo 2000
            End If
            If Mid(MsDet(L, 0), 2, 1) = " " Then
                MsDet(L, C) = "                "
                GoTo 2000
            End If
2000
        Next L
    Next C
    MsMov = 0
    For C = 1 To 240
        If Not (TblConsDet.BOF) And Not (TblConsDet.EOF) Then
            For L = 1 To Lin
                '****************************************************************************************************************
                Cp = McDet(L)
                If Cp <> "" Then
                    If Left(Cp, 2) = "VR" Then
                        MsDet(L, C) = MFormat(TblConsDet(Cp), "9999999999#,##") + " |"
                    End If
                    If Left(Cp, 4) = "UFIR" Then
                        MsDet(L, C) = MFormat(TblConsDet(Cp), "99999999#,####") + " |"
                    End If
                    If Left(Cp, 3) = "Mes" Then
                        MsDet(L, C) = "     " + TblConsDet(Cp) + "   |"
                    End If
                End If
            Next L
            MsMov = MsMov + 1
            TblConsDet.MoveNext
        End If
    Next C
    '****************************************************************************************************************************
    If Not (TblConsDet.EOF) Then
        TblConsDet.MoveFirst
        '****************************************************************************************************************************
        For C = 1 To 240
            If Not (TblConsDet.BOF) And Not (TblConsDet.EOF) Then
                For L = 1 To Lin
                    '****************************************************************************************************************
                    Cp = McDet(L)
                    If Cp <> "" Then
                        If Left(Cp, 3) = "Mes" Then
                            SQL = "SELECT * FROM CafUfir  WHERE Empresa = " + MSqlStr(EmpresaBasica) + " AND MesAno = " + MSqlStr(TblConsDet(Cp))
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            If Not (TblCons.EOF) Then
                                MsDet(Lin + 3, C) = "     " + TblConsDet(Cp) + "   |"
                                MsDet(Lin + 5, C) = MFormat(TblCons("Valor"), "99999999#,####") + " |"
                                MsDet(Lin + 6, C) = MFormat(TblCons("ValorDepreciacao"), "99999999#,####") + " |"
                            End If
                            Set TblCons = Nothing
                        End If
                    End If
                Next L
                TblConsDet.MoveNext
            End If
        Next C
    End If
    '****************************************************************************************************************************
    Arq = PastaLinner + "Video"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Ms = Trim("Empresa:" + TxtEmpresa + " Aquisicao:" + TxtAquisicao + " Taxa:" + TxtTaxa + " Registro:" + TxtRegistro + " " + TxtDescricao)
    Print #1, UCase(Ms)
    Print #1, String(Len(Ms), "-")
    Print #1,
    '****************************************************************************************************************************
    For L = 1 To Lin + 7
        Ms = ""
        For C = 0 To MsMov
            Ms = Ms + MsDet(L, C)
        Next C
        Print #1, Ms
    Next L
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Arq = PastaLinner + "Video": Set Chamada = CreateObject("Wscript.Shell"): Chamada.Run "Notepad.Exe " + Arq, 3, 1: Set Chamada = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub DispDet()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    For C = 1 To 3
        For L = 1 To Lin
            If Mid(MsDet(L, 0), 2, 1) = "+" Then
                MsDet(L, C) = "---------------+"
            End If
            If Mid(MsDet(L, 0), 2, 1) = "|" Then
                MsDet(L, C) = "               |"
            End If
            If Mid(MsDet(L, 0), 2, 1) = " " Then
                MsDet(L, C) = "                "
            End If
        Next L
    Next C
    MsMov = 0
    For C = 1 To 3
        If Not (TblConsDet.BOF) And Not (TblConsDet.EOF) Then
            For L = 1 To Lin
                '****************************************************************************************************************
                Cp = McDet(L)
                If Cp <> "" Then
                    If Left(Cp, 2) = "VR" Then
                        MsDet(L, C) = MFormat(TblConsDet(Cp), "9999999999#,##") + " |"
                    End If
                    If Left(Cp, 4) = "UFIR" Then
                        MsDet(L, C) = MFormat(TblConsDet(Cp), "99999999#,####") + " |"
                    End If
                    If Left(Cp, 3) = "MES" Then
                        MsDet(L, C) = "     " + TblConsDet(Cp) + "   |"
                    End If
                End If
            Next L
            MsMov = MsMov + 1
            TblConsDet.MoveNext
        End If
    Next C
    '****************************************************************************************************************************
    ListaDetalhe.Clear
    For L = 1 To Lin
        Ms = ""
        For C = 0 To 3
            Ms = Ms + MsDet(L, C)
        Next C
        ListaDetalhe.AddItem (Ms)
    Next L
    '****************************************************************************************************************************
    ListaDetalhe.TopIndex = MsTop
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ListaDetalhe_Scroll()
    MsTop = ListaDetalhe.TopIndex
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    Dim Mult As Boolean
    If Opcao = "I" Then
        Mult = False
100
        SQL = "SELECT * FROM CafBens " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + " AND   Classe  = " + MSqlStr(TxtClasse) + Chr(13)
        SQL = SQL + " FOR UPDATE"
        Set TblCafBensLock = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        SQL = "SELECT * FROM CafBens " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + " AND   Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " FOR UPDATE"
        Set TblCafBens = AbreTabela.SqlSELECT(SQL)
        If Not (TblCafBens.EOF) Then
           Set TblCafBens = Nothing
           '****************************************************************************************************************************
            SQL = "SELECT MAX(Registro) AS Registro FROM CafBens " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND Classe  = " + MSqlStr(TxtClasse)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TxtClasse = "" Then TxtClasse = "01"
            If Not (TblCons.EOF) Then
                TxtRegistro = TxtClasse + MFormat(Mid(TblCons("Registro"), 3, 5) + 1, "#####") + "-00"
            Else
                TxtRegistro = TxtClasse + MFormat(1, "#####") + "-00"
            End If
            Set TblCafBensLock = Nothing
            Mult = True
            GoTo 100
        End If
        Set TblCafBens = Nothing
    End If
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "#######-##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Classe": CpoTxt(NCpo) = TxtClasse: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Plaqueta": CpoTxt(NCpo) = TxtPlaqueta: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TxtLocal: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ccusto": CpoTxt(NCpo) = TxtCcusto: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "####-##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fornecedor": CpoTxt(NCpo) = TxtFornecedor: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "FornecedorNome": CpoTxt(NCpo) = TxtFornecedorNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = TxtEspecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = TxtSerie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "ItemNf": CpoTxt(NCpo) = TxtItemNf: CpoMas(NCpo) = "99#"
    NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNfe": CpoTxt(NCpo) = TxtChaveNfe: CpoMas(NCpo) = "A44"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaixaChaveNfe": CpoTxt(NCpo) = TxtBaixaChaveNfe: CpoMas(NCpo) = "A44"
    NCpo = NCpo + 1: Cpo(NCpo) = "Classificacao": CpoTxt(NCpo) = TxtClassificacao: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Area": CpoTxt(NCpo) = TxtArea: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaixaMotivo": CpoTxt(NCpo) = TxtBaixaMotivo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Contabil": CpoTxt(NCpo) = TxtContabil: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ciap": CpoTxt(NCpo) = TxtCiap: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmFormacao": CpoTxt(NCpo) = PDECODE(ChkEmFormacao.Value, True, "X", ""): CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = PDECODE(ChkCOnferidoOk.Value, True, "X", ""): CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Aquisicao": CpoTxt(NCpo) = TxtAquisicao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataBase": CpoTxt(NCpo) = TxtDataBase: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataBaixa": CpoTxt(NCpo) = TxtDataBaixa: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Taxa": CpoTxt(NCpo) = TxtTaxa:  GoSub Nulo: CpoMas(NCpo) = "999#.######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fator": CpoTxt(NCpo) = TxtFator:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrOriginal": CpoTxt(NCpo) = TxtVrOriginal: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrBase": CpoTxt(NCpo) = TxtVrBase:: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrUfirBase": CpoTxt(NCpo) = TxtVrUfirBase:: GoSub Nulo: CpoMas(NCpo) = "999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrUfirBaseDepr": CpoTxt(NCpo) = TxtVrUfirBaseDepr: GoSub Nulo: CpoMas(NCpo) = "999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrCorrecao": CpoTxt(NCpo) = TxtVrCorrecao:: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrDepreciacao": CpoTxt(NCpo) = TxtVrDepreciacao:: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrCorrecaodepr": CpoTxt(NCpo) = TxtVrCorrecaoDepr:: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VrAtual": CpoTxt(NCpo) = TxtVrAtual:: GoSub Nulo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "UfirBase": CpoTxt(NCpo) = TxtUfirBase:: GoSub Nulo: CpoMas(NCpo) = "9999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UfirDepreciacao": CpoTxt(NCpo) = TxtUfirDepreciacao:: GoSub Nulo: CpoMas(NCpo) = "9999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UfirAtual": CpoTxt(NCpo) = TxtUfirAtual:: GoSub Nulo: CpoMas(NCpo) = "9999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoIcms": CpoTxt(NCpo) = TxtCreditoIcms:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoIcmsSt": CpoTxt(NCpo) = TxtCreditoIcmsSt:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoIcmsCt": CpoTxt(NCpo) = TxtCreditoIcmsCt:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoIcmsDa": CpoTxt(NCpo) = TxtCreditoIcmsDa:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDifal": CpoTxt(NCpo) = TxtIcmsDifal:  GoSub Nulo: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CiapInicial": CpoTxt(NCpo) = TxtCiapInicial: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CiapFinal": CpoTxt(NCpo) = TxtCiapFinal: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "ExtemporaneoInicial": CpoTxt(NCpo) = TxtExtemporaneoInicial: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "ExtemporaneoFinal": CpoTxt(NCpo) = TxtExtemporaneoFinal: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CiapEscrituracao": CpoTxt(NCpo) = TxtCiapEscrituracao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CiapInicialParcela": CpoTxt(NCpo) = TxtCiapInicialParcela: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Parcela": CpoTxt(NCpo) = TxtParcela: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vinculo": CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "#######-##"
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CafBensFormacao WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE CafBensEmpenho WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE CafBens "
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
        SQL = SQL + " AND   Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO CafBens(" + Chr(13)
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
        '************************************************************************************************************************
        '***************************************** FORMACAO *********************************************************************
        '************************************************************************************************************************
        If Mult = True Then
           SQL = "UPDATE CafBensFormacaoTmp SET " + Chr(13)
           SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
           AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensFormacao "
        SQL = SQL + " SELECT * FROM CafBensFormacaoTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** EMPENHO **********************************************************************
        '************************************************************************************************************************
        If Mult = True Then
           SQL = "UPDATE CafBensEmpenhoTmp SET " + Chr(13)
           SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
           AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensEmpenho "
        SQL = SQL + " SELECT * FROM CafBensEmpenhoTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção ! ! !"
        '************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CafBens SET " + Chr(13)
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
        SQL = SQL + " WHERE"
        SQL = SQL + " Empresa = " + MSqlStr(TxtEmpresa)
        SQL = SQL + " AND"
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FORMACAO *********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensFormacao "
        SQL = SQL + " SELECT * FROM CafBensFormacaoTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** EMPENHO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensEmpenho "
        SQL = SQL + " SELECT * FROM CafBensEmpenhoTmp WHERE Empresa = " + MSqlStr(TxtEmpresa) + " AND Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    Exit Sub
Nulo:
    If CpoTxt(NCpo) = "" Then CpoTxt(NCpo) = "0"
    Return
End Sub
Private Sub Limpa_Campos()
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    TxtEmpresa = ""
    TxtClasse = ""
    TxtRegistro = ""
    TxtPlaqueta = ""
    TxtLocal = ""
    TxtCcusto = ""
    TxtGrupo = ""
    TxtFornecedor = ""
    TxtFornecedorNome = ""
    TxtDocumento = ""
    TxtEspecie = ""
    TxtSerie = ""
    TxtItemNf = ""
    TxtChaveNfe = ""
    TxtBaixaChaveNfe = ""
    TxtClassificacao = ""
    TxtArea = ""
    TxtBaixaMotivo = ""
    TxtContabil = ""
    TxtCiap = ""
    ChkEmFormacao.Value = False
    ChkCOnferidoOk.Value = False
    TxtDescricao = ""
    TxtObservacao = ""
    TxtAquisicao = ""
    TxtDataBase = ""
    TxtDataBaixa = ""
    TxtTaxa = ""
    TxtFator = ""
    TxtVrOriginal = ""
    TxtVrBase = ""
    TxtVrUfirBase = ""
    TxtVrUfirBaseDepr = ""
    TxtUfirBase = ""
    TxtVrCorrecao = ""
    TxtVrDepreciacao = ""
    TxtUfirDepreciacao = ""
    TxtVrCorrecaoDepr = ""
    TxtVrAtual = ""
    TxtUfirAtual = ""
    TxtCreditoIcms = ""
    TxtCreditoIcmsSt = ""
    TxtCreditoIcmsCt = ""
    TxtCreditoIcmsDa = ""
    TxtIcmsDifal = ""
    TxtCiapInicial = ""
    TxtCiapFinal = ""
    TxtExtemporaneoInicial = ""
    TxtExtemporaneoFinal = ""
    TxtCiapEscrituracao = ""
    TxtCiapInicialParcela = ""
    TxtParcela = ""
    TxtProduto = ""
    TxtVinculo = ""
    
        
    TxtVrBaseCompl = ""
    TxtUfirBaseCompl = ""
    TxtCreditoIcmsCompl = ""
    
    LblEmpresaDescricao.Caption = ""
    LblClasseDescricao.Caption = ""
    LblLocalDescricao.Caption = ""
    LblCcustoDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblDataCalculo.Caption = ""
    LblProdutoDescricao.Caption = ""
    LblVinculoDescricao.Caption = ""
    FocoPoint = False
    MsTop = 0
    FraDetalhe.Visible = False
    CmdDetalhe.Caption = "&Exibir Detalhes"
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    ScrollFormacao = 0
    For A = 0 To 16
        TxtGridFormacao(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE CafBensFormacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCafBensFormacao.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridCafBensFormacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFormacao.DataSource = TblGridCafBensFormacao
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    ScrollEmpenho = 0
    For A = 0 To 6
        TxtGridEmpenho(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE CafBensEmpenhoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCafBensEmpenho.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridCafBensEmpenho.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEmpenho.DataSource = TblGridCafBensEmpenho
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* FORMACAO *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollFormacao.Min = 0
    ScrollFormacao.Value = 0
    ScrollFormacao.Max = 0
    For A = 0 To 16
        TxtGridFormacao(A).Alignment = DBGridFormacao.Columns(A).Alignment
        TxtGridFormacao(A).Top = 0
        TxtGridFormacao(A).Left = PosL
        TxtGridFormacao(A).Width = DBGridFormacao.Columns(A).Width
        ScrollFormacao.Max = ScrollFormacao.Max + DBGridFormacao.Columns(A).Width
        PosL = PosL + DBGridFormacao.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraFormacaoPrincipal.Caption = ""
    FraFormacao.Caption = ""
    FraFormacaoBase.Caption = ""
    FraFormacaoNavega.Caption = ""
    FraFormacaoDados.Caption = ""
    FraFormacaoBase.BorderStyle = 0
    FraFormacaoNavega.BorderStyle = 0
    FraFormacaoDados.BorderStyle = 0
    FraFormacaoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridFormacao.Left = 100
    DBGridFormacao.Top = 50
    DBGridFormacao.Height = 1500
    DBGridFormacao.Width = PosL
    '****************************************************************************************************************************
    FraFormacao.Left = 100
    FraFormacao.Top = 150
    FraFormacao.Height = 2800
    FraFormacao.Width = 10300
    '****************************************************************************************************************************
    FraFormacaoBase.Left = 700
    FraFormacaoBase.Top = 120
    FraFormacaoBase.Height = 2100
    FraFormacaoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraFormacaoNavega.Left = 0
    FraFormacaoNavega.Top = 0
    FraFormacaoNavega.Height = 1550
    FraFormacaoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraFormacaoDados.Left = 0
    FraFormacaoDados.Top = 1600
    FraFormacaoDados.Height = 500
    FraFormacaoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraFormacaoBotao.Left = 1000
    FraFormacaoBotao.Top = 2300
    FraFormacaoBotao.Height = 400
    FraFormacaoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdFormacaoFirst.Left = 100
    CmdFormacaoFirst.Top = 500
    CmdFormacaoFirst.Height = 300
    CmdFormacaoFirst.Width = 300
    '****************************************************************************************************************************
    CmdFormacaoPrevious.Left = 100
    CmdFormacaoPrevious.Top = 800
    CmdFormacaoPrevious.Height = 300
    CmdFormacaoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdFormacaoNext.Left = 100
    CmdFormacaoNext.Top = 1100
    CmdFormacaoNext.Height = 300
    CmdFormacaoNext.Width = 300
    '****************************************************************************************************************************
    CmdFormacaoLast.Left = 100
    CmdFormacaoLast.Top = 1400
    CmdFormacaoLast.Height = 300
    CmdFormacaoLast.Width = 300
    '****************************************************************************************************************************
    CmdFormacaoScroll.Left = 500
    '****************************************************************************************************************************
    '********************************************* EMPENHO **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollEmpenho.Min = 0
    ScrollEmpenho.Value = 0
    ScrollEmpenho.Max = 0
    For A = 0 To 6
        TxtGridEmpenho(A).Alignment = DBGridEmpenho.Columns(A).Alignment
        TxtGridEmpenho(A).Top = 0
        TxtGridEmpenho(A).Left = PosL
        TxtGridEmpenho(A).Width = DBGridEmpenho.Columns(A).Width
        ScrollEmpenho.Max = ScrollEmpenho.Max + DBGridEmpenho.Columns(A).Width
        PosL = PosL + DBGridEmpenho.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraEmpenhoPrincipal.Caption = ""
    FraEmpenho.Caption = ""
    FraEmpenhoBase.Caption = ""
    FraEmpenhoNavega.Caption = ""
    FraEmpenhoDados.Caption = ""
    FraEmpenhoBase.BorderStyle = 0
    FraEmpenhoNavega.BorderStyle = 0
    FraEmpenhoDados.BorderStyle = 0
    FraEmpenhoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridEmpenho.Left = 100
    DBGridEmpenho.Top = 50
    DBGridEmpenho.Height = 1500
    DBGridEmpenho.Width = PosL
    '****************************************************************************************************************************
    FraEmpenho.Left = 100
    FraEmpenho.Top = 150
    FraEmpenho.Height = 2800
    FraEmpenho.Width = 10300
    '****************************************************************************************************************************
    FraEmpenhoBase.Left = 700
    FraEmpenhoBase.Top = 120
    FraEmpenhoBase.Height = 2100
    FraEmpenhoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraEmpenhoNavega.Left = 0
    FraEmpenhoNavega.Top = 0
    FraEmpenhoNavega.Height = 1550
    FraEmpenhoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraEmpenhoDados.Left = 0
    FraEmpenhoDados.Top = 1600
    FraEmpenhoDados.Height = 500
    FraEmpenhoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraEmpenhoBotao.Left = 1000
    FraEmpenhoBotao.Top = 2300
    FraEmpenhoBotao.Height = 400
    FraEmpenhoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdEmpenhoFirst.Left = 100
    CmdEmpenhoFirst.Top = 500
    CmdEmpenhoFirst.Height = 300
    CmdEmpenhoFirst.Width = 300
    '****************************************************************************************************************************
    CmdEmpenhoPrevious.Left = 100
    CmdEmpenhoPrevious.Top = 800
    CmdEmpenhoPrevious.Height = 300
    CmdEmpenhoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdEmpenhoNext.Left = 100
    CmdEmpenhoNext.Top = 1100
    CmdEmpenhoNext.Height = 300
    CmdEmpenhoNext.Width = 300
    '****************************************************************************************************************************
    CmdEmpenhoLast.Left = 100
    CmdEmpenhoLast.Top = 1400
    CmdEmpenhoLast.Height = 300
    CmdEmpenhoLast.Width = 300
    '****************************************************************************************************************************
    CmdEmpenhoScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollEmpenho_Change()
    '********************************************* EMPENHO **********************************************************************
    FraEmpenhoNavega.Left = -ScrollEmpenho.Value
    FraEmpenhoDados.Left = -ScrollEmpenho.Value
End Sub
Private Sub ScrollFormacao_Change()
    '********************************************* FORMACAO *********************************************************************
    FraFormacaoNavega.Left = -ScrollFormacao.Value
    FraFormacaoDados.Left = -ScrollFormacao.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    For A = 0 To 16
        TxtGridFormacao(A) = ""
    Next A
    For A = 0 To 6
        TxtGridEmpenho(A) = ""
    Next A
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraFormacaoDados.Enabled = True
        FraEmpenhoDados.Enabled = True
    Else
        FraFormacaoDados.Enabled = False
        FraEmpenhoDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Or TabNavegacao.Tab = 2 Then
        DispLblNavegacao
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 And ChkEmFormacao.Value = True Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdFormacao(0).SetFocus
        End If
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 2 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdEmpenho(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    CalcularSaldo
    '****************************************************************************************************************************
    '********************************************* EM FORMAÇÃO ******************************************************************
    '****************************************************************************************************************************
    If ChkEmFormacao.Value = True Then
        TxtDataBase = "31/12/2099"
        TxtVrCorrecao = "0,00"
        TxtVrDepreciacao = "0,00"
        TxtVrCorrecaoDepr = "0,00"
        TxtVrAtual = TxtVrBase
        TxtUfirDepreciacao = "0,0000"
        TxtUfirAtual = TxtUfirBase
    End If
    '****************************************************************************************************************************
    '********************************************* DISTRIBUIÇÃO *****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Quantidade) FROM CafBensEmpenhoTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtFatorDistribuido = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If MVal(TxtFatorDistribuido) = 0 Then
        SQL = "DELETE  CafBensEmpenhoTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TxtDocumento = "" Then TxtDocumento = "000000"
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensEmpenhoTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Movimento" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Observacao" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr("00001") + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtDataBase) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtDocumento) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtFator) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtCcusto) + ", " + Chr(13)
        SQL = SQL + MSqlStr("DISTRIBUIDO PELA AQUISIÇÃO") + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        DisplayEmpenho
    End If
    '****************************************************************************************************************************
    If MVal(TxtFatorDistribuido) > MVal(TxtFatorDisp) Then
        MsgBox "Quantidade Superior a Original", vbExclamation, "Atenção ! ! !"
        TabNavegacao.Tab = 2
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
         On Error Resume Next
         TabNavegacao.Tab = 0
         If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
         If TxtClasse = "" Then TxtClasse.SetFocus: Exit Sub
         If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
        'If TxtPlaqueta = "" Then TxtPlaqueta.SetFocus: Exit Sub
         If TxtLocal = "" Then TxtLocal.SetFocus: Exit Sub
         If TxtCcusto = "" Then TxtCcusto.SetFocus: Exit Sub
         If TxtGrupo = "" Then TxtGrupo.SetFocus: Exit Sub
         If TxtFornecedor = "" Then TxtFornecedor = "00000-0"
        'If TxtFornecedorNome = "" Then TxtFornecedorNome.SetFocus: Exit Sub
         If TxtDocumento = "" Then TxtDocumento = "000000"
         If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
         If TxtSerie = "" Then TxtSerie.SetFocus: Exit Sub
         If TxtItemNf = "" Then TxtItemNf.SetFocus: Exit Sub
         
         
         
       
        'If TxtBaixaChaveNfe = "" Then TxtBaixaChaveNfe.SetFocus: Exit Sub
        'If TxtClassificacao = "" Then TxtClassificacao.SetFocus: Exit Sub
         If TxtCiap = "X" And TxtArea = "" Then TxtArea.SetFocus: Exit Sub
         If TxtCiap = "X" And txtbaixa <> "" And TxtBaixaMotivo = "" Then TxtBaixaMotivo.SetFocus: Exit Sub
        'If TxtContabil = "" Then TxtContabil.SetFocus: Exit Sub
        'If TxtCiap = "" Then TxtCiap.SetFocus: Exit Sub
         If TxtDescricao = "" Then TxtDescricao.SetFocus: Exit Sub
         If TxtCiap = "X" And TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
         If TxtAquisicao = "" Then TxtAquisicao.SetFocus: Exit Sub
         If TxtDataBase = "" Then TxtDataBase.SetFocus: Exit Sub
        'If TxtDataBaixa = "" Then TxtDataBaixa.SetFocus: Exit Sub
         If TxtTaxa = "" Then TxtTaxa.SetFocus: Exit Sub
         If TxtFator = "" Then TxtFator = "1 "
         If MVal(TxtVrOriginal) = 0 Then TxtVrOriginal.SetFocus: Exit Sub
         If TxtVrBase = "" Then TxtVrBase.SetFocus: Exit Sub
        'If MVal(TxtVrUfirBase) = 0 Then TxtVrUfirBase.SetFocus: Exit Sub
        'If MVal(TxtVrUfirBaseDepr) = 0 Then TxtVrUfirBaseBaseDepr.SetFocus: Exit Sub
         If MVal(TxtUfirBase) = 0 Then TxtUfirBase = MFormat(MVal(TxtVrBase) / MVal(TxtVrUfirBase), "9999999999#,####")
        'If TxtVrCorrecao = "" Then TxtVrCorrecao.SetFocus: Exit Sub
        'If TxtVrDepreciacao = "" Then TxtVrDepreciacao.SetFocus: Exit Sub
        'If TxtUfirDepreciacao = "" Then TxtUfirDepreciacao.SetFocus: Exit Sub
        'If TxtVrCorrecaodepr = "" Then TxtVrCorrecaodepr.SetFocus: Exit Sub
         If MVal(TxtVrAtual) = 0 Then TxtVrAtual = TxtVrBase
         If MVal(TxtUfirAtual) = 0 Then TxtUfirAtual = TxtUfirBase
         If TxtCiap = "X" Then
             If TxtEspecie = "FE" And TxtChaveNfe = "" Then
                TabNavegacao.Tab = 3: TxtChaveNfe.SetFocus
                Exit Sub
             End If
             If TxtObservacao = "" Then TabNavegacao.Tab = 0: TxtObservacao.SetFocus: Exit Sub
             If TxtParcela = "" Then TabNavegacao.Tab = 3: TxtParcela.SetFocus: Exit Sub
             If TxtCreditoIcms = "" Then TabNavegacao.Tab = 3: TxtCreditoIcms.SetFocus: Exit Sub
             If TxtCreditoIcmsSt = "" Then TabNavegacao.Tab = 3: TxtCreditoIcmsSt.SetFocus: Exit Sub
             If TxtCreditoIcmsCt = "" Then TabNavegacao.Tab = 3: TxtCreditoIcmsCt.SetFocus: Exit Sub
             If TxtCreditoIcmsDa = "" Then TabNavegacao.Tab = 3: TxtCreditoIcmsDa.SetFocus: Exit Sub
             If TxtIcmsDifal = "" Then TabNavegacao.Tab = 3: TxtIcmsDifal.SetFocus: Exit Sub
             If TxtCiapInicial = "" Then TabNavegacao.Tab = 3: TxtCiapInicial.SetFocus: Exit Sub
             If TxtCiapFinal = "" Then TabNavegacao.Tab = 3: TxtCiapFinal.SetFocus: Exit Sub
             If TxtCiapEscrituracao = "" Then TabNavegacao.Tab = 3: TxtCiapEscrituracao.SetFocus: Exit Sub
             If MVal(TxtCiapInicialParcela) = 0 Then TabNavegacao.Tab = 3: TxtCiapInicialParcela.SetFocus: Exit Sub
             If MVal(TxtParcela) = 24 Then GoTo 1000
             If MVal(TxtParcela) = 48 Then GoTo 1000
             TabNavegacao.Tab = 3: TxtParcela.SetFocus: Exit Sub
1000
             If TxtExtemporaneoInicial <> "" Then
                TxtDataBase = PFormat(TxtDataBase, "##/##/####")
                If Format(TxtDataBase, "YYYY/MM") < Format(TxtCiapEscrituracao, "YYYY/MM") Then
                   MsgBox "Verifique Data do Crédito Extemporâneo" + Chr(13) + Chr(13) + "Data Base menor Data Escrituração", vbExclamation, "Atenção ! ! !"
                End If
             End If
         Else
             If TxtCreditoIcms = "" Then TxtCreditoIcms = "0,00"
             If TxtCreditoIcmsSt = "" Then TxtCreditoIcmsSt = "0,00"
             If TxtCreditoIcmsCt = "" Then TxtCreditoIcmsCt = "0,00"
             If TxtCreditoIcmsDa = "" Then TxtCreditoIcmsDa = "0,00"
             If TxtIcmsDifal = "" Then TxtIcmsDifal = "0,00"
         End If
         If TxtProduto = "" Then TxtProduto = "00000-0"
         If TxtVinculo = "" Then TxtVinculo = TxtRegistro
    End If
    If ChkEmFormacao.Value = False Then
       If TxtFornecedor = "" Or TxtFornecedor = "00000-0" Then
          SQL = "SELECT COUNT(*) FROM CafBensFormacaoTmp"
          Set TblCons = AbreTabela.SqlSELECT(SQL)
          If TblCons(0) = 0 Then
             Set TblCons = Nothing
             TabNavegacao.Tab = 0
             MsgBox "Obrigatório Informar Fornecedor", vbExclamation, "Atenção ! ! !"
             TxtFornecedor.SetFocus
             Exit Sub
          End If
          Set TblCons = Nothing
       End If
       If Opcao <> "B" Then
            If TxtCiap = "X" And (TxtProduto = "" Or TxtProduto = "00000-0") Then
               TabNavegacao.Tab = 3
               MsgBox "Obrigatório Informar Produto", vbExclamation, "Atenção ! ! !"
               TxtProduto.SetFocus
                Exit Sub
            End If
       End If
       If TxtVinculo = "" Then TxtVinculo = TxtRegistro
    Else
       If Not (TxtFornecedor = "" Or TxtFornecedor = "00000-0") Then
          MsgBox "Não Informar Fornecedor" + Chr(13) + Chr(13) + "  Bem em Formação ..." + Chr(13) + Chr(13) + "Eliminado o Fornecedor", vbExclamation, "Atenção ! ! !"
          TxtFornecedor = ""
          TxtFornecedorNome = ""
       End If
       If TxtCiap = "X" And Not (TxtProduto = "" Or TxtProduto = "00000-0") Then
          MsgBox "Não Informar Produto" + Chr(13) + Chr(13) + "  Bem em Formação ..." + Chr(13) + Chr(13) + "Eliminado o Produto", vbExclamation, "Atenção ! ! !"
          TxtProduto = ""
          LblProdutoDescricao = ""
       End If
    End If
    If ChkEmFormacao.Value = True Then
        SQL = "SELECT COUNT(*) FROM CafBensFormacaoTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            Set TblCons = Nothing
            MsgBox "Obrigatório pelo menos um Componente", vbExclamation, "Atenção ! ! !"
            TabNavegacao.Tab = 1
            CmdFormacao(0).SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    CalcularSinal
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
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdBaixa" Then
        Opcao = "B"
        Desativa_Botao
        Gravar.Caption = "&Baixar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptClasse.Visible = True
        OptRegistro.Visible = True
        Navega.Visible = True
        OptClasse.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmCafRelsBens.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCafBens.Show
    End If
    If Button.Key = "CmdImportar" Then
        ImportarGems
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        HelpPdf = "F:\Integrado\" + CaminhoOracle + "\Help\" + Mid(Me.Name, 4) + ".Pdf"
        ViewPdf (HelpPdf)
        Exit Sub
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao(0) = Trim("REGISTRO : " + TxtRegistro + "         EMPRESA : " + TxtEmpresa + "    CLASSE : " + TxtClasse + "-" + LblClasseDescricao)
        LblNavegacao(1) = Trim(TxtFator + " " + TxtDescricao)
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    For A = 0 To 16
        TxtGridFormacao(A) = ""
    Next A
    For A = 0 To 6
        TxtGridEmpenho(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If LblDataCalculo = "" Then
        SQL = "SELECT Max(SUBSTR(MesAno,4,4)||SUBSTR(MesAno,1,2)) AS DataCalculo FROM CafBensCalc " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblCons("DataCalculo"))) Then
            UltimoMes = MDataUlt(Right(TblCons("DataCalculo"), 2) + "/" + Left(TblCons("DataCalculo"), 4))
        Else
            UltimoMes = MDataUlt(MDataAnt(Format(TblWorkEmp("Data"), "MM/YYYY")))
        End If
        Set TblCons = Nothing
        If CDate(TxtDataBase) < CDate(UltimoMes) Then
           Me.Hide
           Msg = MsgBox("ESTA ROTINA INFLUÊNCIA SALDOS DE RAZÕES E RELATÓRIOS" + Chr(13) + "DE MESES ANTERIORES" + Chr(13) + Chr(13) + "Deseja calcular valores até " + UltimoMes + " ???", vbExclamation + vbYesNo, "Atenção !!!")
           Me.Show: DoEvents
           If Msg = vbYes Then
              MesBase = Format(TxtDataBase, "MMYY")
              '****************************************************************************************************************************
              Screen.MousePointer = vbHourglass
              '****************************************************************************************************************************
              Titulo = Me.Caption
              '****************************************************************************************************************************
              While Not (MDataInv(MesBase) > MDataInv(Format(UltimoMes, "MMYY")))
                  '************************************************************************************************************************
                  Me.Caption = Titulo + "  Mes : " + MesBase: DoEvents
                  '************************************************************************************************************************
                  Calcular (MesBase)
                  MesBase = MDataPrx(MesBase)
              Wend
              '****************************************************************************************************************************
              Me.Caption = Titulo: DoEvents
              '****************************************************************************************************************************
              Screen.MousePointer = 0
              '****************************************************************************************************************************
           End If
        End If
    End If
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtClasse.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCafBens.MoveFirst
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
    If TblCafBens.BOF Then Exit Sub
    TblCafBens.MovePrevious
    If TblCafBens.BOF Then Exit Sub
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
    If TblCafBens.EOF Then Exit Sub
    TblCafBens.MoveNext
    If TblCafBens.EOF Then Exit Sub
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
    TblCafBens.MoveLast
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
    Navega.SelStart = TblCafBens.AbsolutePosition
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
    TblCafBens.MoveFirst
    TblCafBens.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptClasse_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafBens WHERE Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY Classe, Registro"
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    TblCafBens.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptClasse_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafBens WHERE Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY Registro"
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    TblCafBens.MoveFirst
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
Private Sub TxtEmpresa_GotFocus()
    If TlbOpcoes.Buttons(10).Enabled = True Then Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtRegistro <> "" Then
            MsgBox "Empresa Não Cadastrada", vbExclamation, "Atenção ! ! !"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtClasse_GotFocus()
    MensStatusBar "[F1]-Grid [F5]-Bens"
    If Opcao <> "" And TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica: DescricaoEmpresa
    TxtClasse.SelStart = 0
    TxtClasse.SelLength = Len(TxtClasse)
    TxtClasse.BackColor = &H80000016
End Sub
Private Sub TxtClasse_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF5 Then
        TxtRegistro.SetFocus
        TxtRegistro = TxtClasse
        FocoPoint = True
        If TxtClasse <> "" Then
            Transfer = "CAFBENS " + TxtClasse
        Else
            Transfer = ""
        End If
        Set Foco = Me.TxtRegistro
        FrmGridCafBens.Show
        Exit Sub
    End If
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClasse = ""
        FocoPoint = True
        Set Foco = Me.TxtClasse
        FrmGridCafClasse.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtClasse_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClasse_LostFocus()
    TxtClasse.BackColor = &H80000005
    If TxtEmpresa = "" Then Exit Sub
    If Len(TxtClasse) <> 0 Then
        MascTip = "##": MascCpo = TxtClasse: Mascara: TxtClasse = MascRet
        DescricaoClasse
    Else
        LblClasseDescricao = ""
    End If
End Sub
Private Sub DescricaoClasse()
    On Error Resume Next
    SQL = "SELECT * FROM CafClasse WHERE Codigo = " + MSqlStr(TxtClasse)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblClasseDescricao.Caption = TblCons("Nome")
    Else
        LblClasseDescricao.Caption = ""
        If TxtRegistro <> "" Then
            MsgBox "Classe Não Cadastrada", vbExclamation, "Atenção ! ! !"
            TxtClasse.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRegistro_GotFocus()
    MensStatusBar "[F1]-Grid [F5]-S/Inf.Cont"
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "SELECT MAX(Registro) AS Registro FROM CafBens " + Chr(13)
        SQL = SQL + " WHERE Classe = " + MSqlStr(TxtClasse)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TxtClasse = "" Then TxtClasse = "01"
        If Not (TblCons.EOF) Then
            TxtRegistro = TxtClasse + MFormat(MVal(Mid(TblCons("Registro"), 3, 5)) + 1, "#####") + "-00"
        Else
            TxtRegistro = TxtClasse + MFormat(1, "#####") + "-00"
        End If
        Screen.MousePointer = 0
    End If
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = TxtClasse
        FocoPoint = True
        If TxtClasse <> "" Then
            Transfer = "CAFBENS " + TxtClasse
        Else
            Transfer = ""
        End If
        Set Foco = Me.TxtRegistro
        FrmGridCafBens.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtRegistro = TxtClasse
        FocoPoint = True
        If TxtClasse <> "" Then
            Transfer = "CAFBENS " + TxtClasse
        Else
            Transfer = ""
        End If
        Set Foco = Me.TxtRegistro
        FrmGridCafBensCont.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "A" Then TxtLocal.SetFocus: Exit Sub
        If Opcao = "B" Then TxtDataBaixa.SetFocus: Exit Sub
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If FocoPoint = True Then Exit Sub
    If TxtEmpresa = "" Then Exit Sub
    If Len(TxtRegistro) = 2 Then Exit Sub
    If TxtRegistro = "" Then TxtClasse.SetFocus: Exit Sub
    If Len(Replace(TxtRegistro, "-", "")) < 3 Then
        TxtRegistro.SetFocus
        Exit Sub
    End If
    TxtClasse = Left(TxtRegistro, 2)
    DescricaoClasse
    If Len(TxtRegistro) <> 0 Then
        MascTip = "#######-##": MascCpo = TxtRegistro: Mascara: TxtRegistro = TxtClasse + Mid(MascRet, 3)
        TestaExistencia
    End If
End Sub
Private Sub TestaExistencia()
    If TxtVinculo = "" Then TxtVinculo = TxtRegistro
    If Opcao = "C" Then
        Exit Sub
    End If
    SQL = "SELECT * FROM CafBens "
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBens.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
            Limpa_Campos
            TxtClasse.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        On Error Resume Next
        If Opcao = "A" Then Ler_Tabela: TxtLocal.SetFocus: Exit Sub
        If Opcao = "B" Then Ler_Tabela: TxtDataBaixa.SetFocus: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "I" Then
            If Right(TxtRegistro, 2) <> "01" Then
                Registro = TxtRegistro
                SQL = "SELECT * FROM CafBens "
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
                SQL = SQL + " AND   Registro = " + MSqlStr(Left(TxtRegistro, 8) + "01")
                Set TblCafBens = AbreTabela.SqlSELECT(SQL)
                If Not (TblCafBens.EOF) Then
                    Ler_Tabela
                    TxtRegistro = Registro
                End If
            End If
        End If
        If Opcao = "A" Or Opcao = "B" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
            TxtClasse.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtPlaqueta_GotFocus()
    TxtPlaqueta.SelStart = 0
    TxtPlaqueta.SelLength = Len(TxtPlaqueta)
    TxtPlaqueta.BackColor = &H80000016
End Sub
Private Sub TxtPlaqueta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPlaqueta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPlaqueta_LostFocus()
    TxtPlaqueta.BackColor = &H80000005
End Sub
Private Sub TxtLocal_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLocal.SelStart = 0
    TxtLocal.SelLength = Len(TxtLocal)
    TxtLocal.BackColor = &H80000016
End Sub
Private Sub TxtLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocal = ""
        FocoPoint = True
        Set Foco = Me.TxtLocal
        FrmGridCafLocal.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLocal_LostFocus()
    TxtLocal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        MascTip = "##": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        DescricaoLocal
    End If
End Sub
Private Sub DescricaoLocal()
    On Error Resume Next
    SQL = "SELECT * FROM CafLocal WHERE Codigo = " + MSqlStr(TxtLocal)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblLocalDescricao.Caption = TblCons("Nome")
    Else
        LblLocalDescricao.Caption = ""
        If TxtLocal <> "" Then
            MsgBox "Local Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtLocal.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCcusto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCcusto.SelStart = 0
    TxtCcusto.SelLength = Len(TxtCcusto)
    TxtCcusto.BackColor = &H80000016
End Sub
Private Sub TxtCcusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCcusto = ""
        FocoPoint = True
        Set Foco = Me.TxtCcusto
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCcusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCcusto_LostFocus()
    TxtCcusto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCcusto) <> 0 Then
        MascTip = "#####": MascCpo = TxtCcusto: Mascara: TxtCcusto = MascRet
        DescricaoCcusto
    End If
End Sub
Private Sub DescricaoCcusto()
    On Error Resume Next
    SQL = "SELECT * FROM CadCcusto WHERE Codigo = " + MSqlStr(TxtCcusto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCcustoDescricao.Caption = TblCons("Nome")
    Else
        LblCcustoDescricao.Caption = ""
        If TxtCcusto <> "" Then
            MsgBox "Ccusto Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtCcusto.SetFocus
        End If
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
        Set Foco = Me.TxtGrupo
        FrmGridCafGrupo.Show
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGrupo_LostFocus()
    TxtGrupo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        MascTip = "####-##": MascCpo = TxtGrupo: Mascara: TxtGrupo = MascRet
        DescricaoGrupo
    End If
End Sub
Private Sub DescricaoGrupo()
    On Error Resume Next
    SQL = "SELECT * FROM CafGrupo WHERE Codigo = " + MSqlStr(TxtGrupo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = Trim(TblCons("Nome")) + "/" + Trim(TblCons("SubGrupo"))
    Else
        LblGrupoDescricao.Caption = ""
        If TxtGrupo <> "" Then
            MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtGrupo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFornecedor_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFornecedor.SelStart = 0
    TxtFornecedor.SelLength = Len(TxtFornecedor)
    TxtFornecedor.BackColor = &H80000016
End Sub
Private Sub TxtFornecedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFornecedor = ""
        FocoPoint = True
        Set Foco = Me.TxtFornecedor
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFornecedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFornecedor_LostFocus()
    TxtFornecedor.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtFornecedor) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtFornecedor: Mascara: TxtFornecedor = MascRet
        DescricaoFornecedor
    End If
End Sub
Private Sub DescricaoFornecedor()
    If TxtFornecedor = "00000-0" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtFornecedor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       If TxtFornecedorNome = "" Then
          TxtFornecedorNome = TblCons("Nome")
       End If
    Else
        TxtFornecedorNome = ""
        If TxtFornecedor <> "" Then
            MsgBox "Fornecedor Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtFornecedor = ""
            TxtFornecedor.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFornecedorNome_GotFocus()
    TxtFornecedorNome.SelStart = 0
    TxtFornecedorNome.SelLength = Len(TxtFornecedorNome)
    TxtFornecedorNome.BackColor = &H80000016
End Sub
Private Sub TxtFornecedorNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFornecedorNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFornecedorNome_LostFocus()
    TxtFornecedorNome.BackColor = &H80000005
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
End Sub
Private Sub TxtEspecie_GotFocus()
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    TxtEspecie.BackColor = &H80000005
    If TxtEspecie = "FE" Then
       TxtChaveNfe.Enabled = True
    Else
       TxtChaveNfe = ""
       TxtChaveNfe.Enabled = False
    End If
End Sub
Private Sub TxtSerie_GotFocus()
    TxtSerie.SelStart = 0
    TxtSerie.SelLength = Len(TxtSerie)
    TxtSerie.BackColor = &H80000016
End Sub
Private Sub TxtSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
End Sub
Private Sub TxtItemNf_GotFocus()
    TxtItemNf.SelStart = 0
    TxtItemNf.SelLength = Len(TxtItemNf)
    TxtItemNf.BackColor = &H80000016
End Sub
Private Sub TxtItemNf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtItemNf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtItemNf_LostFocus()
    TxtItemNf.BackColor = &H80000005
    If Len(TxtItemNf) <> 0 Then
        MascTip = "99#": MascCpo = TxtItemNf: Mascara: TxtItemNf = MascRet
    End If
End Sub
Private Sub TxtChaveNfe_GotFocus()
    If TxtEspecie = "" Then
      TabNavegacao.Tab = 0
      TxtEspecie.SetFocus
      Exit Sub
    End If
    TxtChaveNfe.SelStart = 0
    TxtChaveNfe.SelLength = Len(TxtChaveNfe)
    TxtChaveNfe.BackColor = &H80000016
End Sub
Private Sub TxtChaveNfe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChaveNfe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChaveNfe_LostFocus()
    TxtChaveNfe.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtChaveNfe) = 0 And Not (TxtEspecie = "FE" Or TxtEspecie = "55") Then
       Exit Sub
    End If
    If Len(TxtChaveNfe) <> 0 And Not (TxtEspecie = "FE" Or TxtEspecie = "55") Then
            MsgBox "Especie de Documento não Admite ChaveNFe !!!", vbExclamation, "Atenção  ! ! !"
            TxtChaveNfe.SetFocus
            Exit Sub
    End If
    If Len(TxtChaveNfe) = 0 And (TxtEspecie = "FE" Or TxtEspecie = "55") Then
            MsgBox "Especie de Documento Obriga a ChaveNFe !!!", vbExclamation, "Atenção  ! ! !"
            TxtEspecie.SetFocus
            Exit Sub
    End If
    If (TxtEspecie = "FE" Or TxtEspecie = "55") Then
        If Len(TxtChaveNfe) <> 0 And Len(TxtChaveNfe) <> 44 Then
            MsgBox "Quantidade de Digitos Inválido !!!", vbExclamation, "Atenção  ! ! !"
            TxtChaveNfe.SetFocus
            Exit Sub
        End If
        If MVal(Mid(TxtChaveNfe, 26, 9)) <> MVal(TxtDocumento) Then
            MsgBox "Chave NFE não é deste documento !!!", vbExclamation, "Atenção  ! ! !"
            TxtDocumento.SetFocus
            Exit Sub
        End If
        ChaveAcesso = Left(TxtChaveNfe, 43)
        Tamanho# = Len(ChaveAcesso)
        B$ = Right("4329876543298765432987654329876543298765432", Tamanho#)
        C# = 0
        For A = 1 To Tamanho#
            H# = Val(Mid(ChaveAcesso, A, 1)) * Val(Mid(B$, A, 1))
            C# = C# + H#
        Next A
        d# = C# Mod 11
        If d# = 0 Or d# = 1 Then
            E# = 0
        Else
            E# = 11 - d#
        End If
        DacKey = Right(Str$(E#), 1)
        If MVal(Right(TxtChaveNfe, 1)) <> MVal(DacKey) Then
            MsgBox "DAC da Chave NFE não confere !!!", vbExclamation, "Atenção  ! ! !"
            TxtChaveNfe.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtBaixaChaveNfe_GotFocus()
    TxtBaixaChaveNfe.SelStart = 0
    TxtBaixaChaveNfe.SelLength = Len(TxtBaixaChaveNfe)
    TxtBaixaChaveNfe.BackColor = &H80000016
End Sub
Private Sub TxtBaixaChaveNfe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaixaChaveNfe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaixaChaveNfe_LostFocus()
    TxtBaixaChaveNfe.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBaixaChaveNfe) <> 0 And Len(TxtBaixaChaveNfe) <> 44 Then
        MsgBox "Quantidade de Digitos Inválido !!!", vbExclamation, "Atenção  ! ! !"
        TxtBaixaChaveNfe.SetFocus
        Exit Sub
    End If
    ChaveAcesso = Left(TxtBaixaChaveNfe, 43)
    Tamanho# = Len(ChaveAcesso)
    B$ = Right("4329876543298765432987654329876543298765432", Tamanho#)
    C# = 0
    For A = 1 To Tamanho#
        H# = Val(Mid(ChaveAcesso, A, 1)) * Val(Mid(B$, A, 1))
        C# = C# + H#
    Next A
    d# = C# Mod 11
    If d# = 0 Or d# = 1 Then
        E# = 0
    Else
        E# = 11 - d#
    End If
    DacKey = Right(Str$(E#), 1)
    If MVal(Right(TxtBaixaChaveNfe, 1)) <> MVal(DacKey) Then
        MsgBox "DAC da Chave NFE não confere !!!", vbExclamation, "Atenção  ! ! !"
        TxtBaixaChaveNfe.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtClassificacao_GotFocus()
    TxtClassificacao.SelStart = 0
    TxtClassificacao.SelLength = Len(TxtClassificacao)
    TxtClassificacao.BackColor = &H80000016
End Sub
Private Sub TxtClassificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClassificacao_LostFocus()
    TxtClassificacao.BackColor = &H80000005
End Sub
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Private Sub FraCadastroPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    TxtArea.Width = 585
    TxtArea = Trim(Left(TxtArea, 6))
    TxtBaixaMotivo.Width = 585
    TxtBaixaMotivo = Trim(Left(TxtBaixaMotivo, 6))
    DoEvents
End Sub
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Private Sub TxtArea_GotFocus()
    TxtArea.SelStart = 0
    TxtArea.SelLength = Len(TxtArea)
    If TxtArea.Width = 585 Then
        TxtArea.BackColor = &H80000016
    Else
        TxtArea.BackColor = &H80000005
    End If
End Sub
Private Sub TxtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtArea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("5") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtArea_LostFocus()
    TxtArea.BackColor = &H80000005
    TxtArea.Width = 585
    If Val(TxtArea) = 0 Then TxtArea = ""
End Sub
Private Sub TxtArea_DropDown()
    TxtArea.Width = 3000
End Sub
Private Sub TxtArea_Click()
    TxtArea.Width = 585
    TxtArea = Trim(Left(TxtArea, 5))
End Sub
Private Sub TxtBaixaMotivo_GotFocus()
    If TxtDataBaixa = "" Then TxtBaixaMotivo = ""
    TxtBaixaMotivo.SelStart = 0
    TxtBaixaMotivo.SelLength = Len(TxtBaixaMotivo)
    If TxtBaixaMotivo.Width = 585 Then
        TxtBaixaMotivo.BackColor = &H80000016
    Else
        TxtBaixaMotivo.BackColor = &H80000005
    End If
End Sub
Private Sub TxtBaixaMotivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaixaMotivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       If TxtCiap = "X" Then
          TabNavegacao.Tab = 3
          TxtBaixaChaveNfe.SetFocus
       Else
          Botao_Gravar
       End If
       Exit Sub
    End If
    If KeyAscii < Asc("1") Or KeyAscii > Asc("4") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaixaMotivo_LostFocus()
    TxtBaixaMotivo.BackColor = &H80000005
    TxtBaixaMotivo.Width = 585
    If Val(TxtBaixaMotivo) = 0 Then TxtBaixaMotivo = ""
    If TxtDataBaixa = "" Then TxtBaixaMotivo = ""
End Sub
Private Sub TxtBaixaMotivo_DropDown()
    TxtBaixaMotivo.Width = 4000
End Sub
Private Sub TxtBaixaMotivo_Click()
    TxtBaixaMotivo.Width = 585
    TxtBaixaMotivo = Trim(Left(TxtBaixaMotivo, 5))
End Sub
Private Sub TxtContabil_DblClick()
    If Trim(TxtContabil) = "" Then TxtContabil = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtContabil) = "X" Then TxtContabil = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtContabil_GotFocus()
    TxtContabil.SelStart = 0
    TxtContabil.SelLength = Len(TxtContabil)
    TxtContabil.BackColor = &H80000016
End Sub
Private Sub TxtContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtContabil_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabil_LostFocus()
    TxtContabil.BackColor = &H80000005
End Sub
Private Sub TxtCiap_DblClick()
    If Trim(TxtCiap) = "" Then TxtCiap = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtCiap) = "X" Then TxtCiap = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCiap_GotFocus()
    TxtCiap.SelStart = 0
    TxtCiap.SelLength = Len(TxtCiap)
    TxtCiap.BackColor = &H80000016
End Sub
Private Sub TxtCiap_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiap_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtCiap_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCiap_LostFocus()
    TxtCiap.BackColor = &H80000005
    If TxtCiap = "" Then LblObservacao = "&Observações :"
    If TxtCiap = "X" Then LblObservacao = "&Função Bem :"
End Sub
Private Sub ChkEmFormacao_Click(Value As Integer)
    CmdFormacao(0).Visible = False
    CmdFormacao(1).Visible = False
    If ChkEmFormacao.Value = False And TxtDataBase = "31/12/2099" Then
        TxtDataBase = TblWorkEmp("Data")
        If TxtCiap = "X" Then
           TxtCiapFinal = MDataUlt(MDataPrx(TxtCiapInicial, MVal(TxtParcela) - 1))
           MsgBox "Data Base e Data CiapFinal na Aba Sped" + Chr(13) + "Foram Alteradas Automaticamente," + Chr(13) + Chr(13) + "Confirme as Data Calculadas ...", vbExclamation, "Atenção ! ! !"
        End If
    End If
    If ChkEmFormacao.Value = True Then
        TxtDataBase = "31/12/2099"
        TxtVrCorrecao = "0,00"
        TxtVrDepreciacao = "0,00"
        TxtVrCorrecaoDepr = "0,00"
        TxtVrAtual = TxtVrBase
        TxtUfirDepreciacao = "0,0000"
        TxtUfirAtual = TxtUfirBase
        CmdFormacao(0).Visible = True
        CmdFormacao(1).Visible = True
    End If
End Sub
Private Sub TxtDescricao_Change()
    LblVinculoDescricao = TxtDescricao
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtAquisicao_GotFocus()
    If Opcao = "I" And (TxtAquisicao = "" Or Val(TxtAquisicao) = 0) Then
        TxtAquisicao = CStr(TblWorkEmp("Data"))
    End If
    TxtAquisicao.SelStart = 0
    TxtAquisicao.SelLength = Len(TxtAquisicao)
    TxtAquisicao.BackColor = &H80000016
End Sub
Private Sub TxtAquisicao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAquisicao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAquisicao_LostFocus()
    TxtAquisicao.BackColor = &H80000005
    If Len(TxtAquisicao) <> 0 Then
        Set Foco = Me.TxtAquisicao
        MascTip = "##/##/####": MascCpo = TxtAquisicao: Mascara: TxtAquisicao = MascRet
    End If
End Sub
Private Sub TxtDataBase_GotFocus()
    If Opcao = "I" And (TxtDataBase = "" Or Val(TxtDataBase) = 0) Then
        TxtDataBase = TxtAquisicao
    End If
    TxtDataBase.SelStart = 0
    TxtDataBase.SelLength = Len(TxtDataBase)
    TxtDataBase.BackColor = &H80000016
End Sub
Private Sub TxtDataBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Then
            TxtVrOriginal.SetFocus
        Else
            Botao_Gravar
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBase_LostFocus()
    TxtDataBase.BackColor = &H80000005
    If Len(TxtDataBase) <> 0 Then
        Set Foco = Me.TxtDataBase
        MascTip = "##/##/####": MascCpo = TxtDataBase: Mascara: TxtDataBase = MascRet
        If TxtAquisicao <> "" Then
            If CDate(TxtDataBase) < CDate(TxtAquisicao) Then
                TxtAquisicao.SetFocus
                Exit Sub
            End If
        End If
        DescricaoUfir
    End If
End Sub
Private Sub DescricaoUfir()
    On Error Resume Next
    SQL = "SELECT * FROM CafUfir  WHERE Empresa = " + MSqlStr(EmpresaBasica) + " AND MesAno = " + MSqlStr(Right(TxtDataBase, 7))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtVrUfirBase = TblCons("Valor")
        MascTip = "99999999#,####": MascCpo = TxtVrUfirBase: Mascara: TxtVrUfirBase = MascRet
        TxtVrUfirBaseDepr = TblCons("ValorDepreciacao")
        MascTip = "99999999#,####": MascCpo = TxtVrUfirBaseDepr: Mascara: TxtVrUfirBaseDepr = MascRet
    Else
        MsgBox "Ufir Não Cadastrado", vbExclamation, "Atenção ! ! !"
        TxtDataBase.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDataBaixa_GotFocus()
    If Opcao = "I" And (TxtDataBaixa = "" Or Val(TxtDataBaixa) = 0) Then
        TxtDataBaixa = CStr(TblWorkEmp("Data"))
    End If
    TxtDataBaixa.SelStart = 0
    TxtDataBaixa.SelLength = Len(TxtDataBaixa)
    TxtDataBaixa.BackColor = &H80000016
End Sub
Private Sub TxtDataBaixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TxtBaixaMotivo.SetFocus
End Sub
Private Sub TxtDataBaixa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtBaixaMotivo.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataBaixa_LostFocus()
    TxtDataBaixa.BackColor = &H80000005
    If Len(TxtDataBaixa) <> 0 Then
        Set Foco = Me.TxtDataBaixa
        MascTip = "##/##/####": MascCpo = TxtDataBaixa: Mascara: TxtDataBaixa = MascRet
        DescricaoUfirBaixa
    End If
End Sub
Private Sub DescricaoUfirBaixa()
    On Error Resume Next
    SQL = "SELECT * FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + " AND  MesAno = " + MSqlStr(Right(TxtDataBaixa, 7))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Ufir Não Cadastrado", vbExclamation, "Atenção ! ! !"
        TxtDataBaixa.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdCalc_Click()
    If TxtAquisicao = "" Or TxtDataBase = "" Then
        MsgBox "Informe Data Aquisição e/ou Data Base ", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
    If CDate(TxtAquisicao) >= CDate(TxtDataBase) Then
        MsgBox "Data Base tem que ser maior Aquisição", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
    If MVal(TxtVrDepreciacao) <> 0 Then
       MsgBox "Não pode haver Depreciação calculada pelo sistema", vbExclamation, "Atenção ! ! !"
       Exit Sub
    End If
    If MVal(TxtVrOriginal) = 0 Then
       MsgBox "Informe Valor Original", vbExclamation, "Atenção ! ! !"
       TxtVrOriginal.SetFocus
       Exit Sub
    End If
    If MVal(TxtVrBase) = 0 Then
       MsgBox "Informe Valor Base", vbExclamation, "Atenção ! ! !"
       TxtVrBase.SetFocus
       Exit Sub
    End If
    If Format(TblWorkEmp("Data"), "MMYY") <> Format(TxtDataBase, "MMYY") Then
       MsgBox "Mes/ano de Serviço tem que ser igual mês/ano Data Base", vbExclamation, "Atenção ! ! !"
       Exit Sub
    End If
    Taxa = MVal(UCase(InputBox("INFORME TAXA DE DEPRECIAÇÃO PADRÃO ???", "ATENÇÃO ! ! !", TxtTaxa, MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900)))
    NewTaxa = (MVal(TxtVrOriginal) * MVal(Taxa)) / MVal(TxtVrBase)
    MascTip = "99#,######": MascCpo = NewTaxa: Mascara: TxtTaxa = MascRet
End Sub
Private Sub TxtTaxa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTaxa.SelStart = 0
    TxtTaxa.SelLength = Len(TxtTaxa)
    TxtTaxa.BackColor = &H80000016
End Sub
Private Sub TxtTaxa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTaxa = ""
        FocoPoint = True
        Set Foco = Me.TxtTaxa
        FrmGridCafProdutoTipi.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTaxa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTaxa_LostFocus()
    TxtTaxa.BackColor = &H80000005
    If Len(TxtTaxa) <> 0 Then
        MascTip = "99#,######": MascCpo = TxtTaxa: Mascara: TxtTaxa = MascRet
    End If
End Sub
Private Sub TxtFator_Change()
    TxtFatorDisp = TxtFator
End Sub
Private Sub TxtFator_GotFocus()
    TxtFator.SelStart = 0
    TxtFator.SelLength = Len(TxtFator)
    TxtFator.BackColor = &H80000016
End Sub
Private Sub TxtFator_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFator_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFator_LostFocus()
    TxtFator.BackColor = &H80000005
End Sub
Private Sub TxtVrOriginal_GotFocus()
    TxtVrOriginal.SelStart = 0
    TxtVrOriginal.SelLength = Len(TxtVrOriginal)
    TxtVrOriginal.BackColor = &H80000016
End Sub
Private Sub TxtVrOriginal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrOriginal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrOriginal_LostFocus()
    TxtVrOriginal.BackColor = &H80000005
    If Len(TxtVrOriginal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrOriginal: Mascara: TxtVrOriginal = MascRet
    End If
End Sub
Private Sub TxtVrBase_GotFocus()
    If TxtVrBase = "" Then TxtVrBase = TxtVrOriginal
    TxtVrBase.SelStart = 0
    TxtVrBase.SelLength = Len(TxtVrBase)
    TxtVrBase.BackColor = &H80000016
End Sub
Private Sub TxtVrBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrBase_LostFocus()
    TxtVrBase.BackColor = &H80000005
'    If TxtRegistro <> "" And MVal(TxtVrBase) = 0 Then TxtVrBase = TxtVrOriginal
    If Len(TxtVrBase) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrBase: Mascara: TxtVrBase = MascRet
        CalcularSaldo
    End If
End Sub
Private Sub TxtVrUfirBase_GotFocus()
    TxtVrUfirBase.SelStart = 0
    TxtVrUfirBase.SelLength = Len(TxtVrUfirBase)
    TxtVrUfirBase.BackColor = &H80000016
End Sub
Private Sub TxtVrUfirBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrUfirBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrUfirBase_LostFocus()
    TxtVrUfirBase.BackColor = &H80000005
    If Len(TxtVrUfirBase) <> 0 Then
        MascTip = "99999999#,####": MascCpo = TxtVrUfirBase: Mascara: TxtVrUfirBase = MascRet
    End If
End Sub
Private Sub TxtVrUfirBaseDepr_GotFocus()
    TxtVrUfirBaseDepr.SelStart = 0
    TxtVrUfirBaseDepr.SelLength = Len(TxtVrUfirBaseDepr)
    TxtVrUfirBaseDepr.BackColor = &H80000016
End Sub
Private Sub TxtVrUfirBaseDepr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrUfirBaseDepr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrUfirBaseDepr_LostFocus()
    TxtVrUfirBaseDepr.BackColor = &H80000005
    If Len(TxtVrUfirBaseDepr) <> 0 Then
        MascTip = "99999999#,####": MascCpo = TxtVrUfirBaseDepr: Mascara: TxtVrUfirBaseDepr = MascRet
    End If
End Sub
Private Sub TxtUfirBase_GotFocus()
    TxtUfirBase.SelStart = 0
    TxtUfirBase.SelLength = Len(TxtUfirBase)
    TxtUfirBase.BackColor = &H80000016
End Sub
Private Sub TxtUfirBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUfirBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUfirBase_LostFocus()
    TxtUfirBase.BackColor = &H80000005
    If Len(TxtUfirBase) <> 0 Then
        MascTip = "9999999999#,####": MascCpo = TxtUfirBase: Mascara: TxtUfirBase = MascRet
    End If
End Sub
Private Sub TxtVrCorrecao_GotFocus()
    TxtVrCorrecao.SelStart = 0
    TxtVrCorrecao.SelLength = Len(TxtVrCorrecao)
    TxtVrCorrecao.BackColor = &H80000016
End Sub
Private Sub TxtVrCorrecao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrCorrecao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrCorrecao_LostFocus()
    TxtVrCorrecao.BackColor = &H80000005
    If Len(TxtVrCorrecao) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrCorrecao: Mascara: TxtVrCorrecao = MascRet
        CalcularSaldo
    End If
End Sub
Private Sub TxtVrDepreciacao_GotFocus()
    TxtVrDepreciacao.SelStart = 0
    TxtVrDepreciacao.SelLength = Len(TxtVrDepreciacao)
    TxtVrDepreciacao.BackColor = &H80000016
End Sub
Private Sub TxtVrDepreciacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrDepreciacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrDepreciacao_LostFocus()
    TxtVrDepreciacao.BackColor = &H80000005
    If Len(TxtVrDepreciacao) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrDepreciacao: Mascara: TxtVrDepreciacao = MascRet
        CalcularSaldo
    End If
End Sub
Private Sub TxtUfirDepreciacao_GotFocus()
    TxtUfirDepreciacao.SelStart = 0
    TxtUfirDepreciacao.SelLength = Len(TxtUfirDepreciacao)
    TxtUfirDepreciacao.BackColor = &H80000016
End Sub
Private Sub TxtUfirDepreciacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUfirDepreciacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUfirDepreciacao_LostFocus()
    TxtUfirDepreciacao.BackColor = &H80000005
    If Len(TxtUfirDepreciacao) <> 0 Then
        MascTip = "9999999999#,####": MascCpo = TxtUfirDepreciacao: Mascara: TxtUfirDepreciacao = MascRet
        CalcularSaldo
    End If
End Sub
Private Sub TxtVrCorrecaodepr_GotFocus()
    TxtVrCorrecaoDepr.SelStart = 0
    TxtVrCorrecaoDepr.SelLength = Len(TxtVrCorrecaoDepr)
    TxtVrCorrecaoDepr.BackColor = &H80000016
End Sub
Private Sub TxtVrCorrecaodepr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrCorrecaodepr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrCorrecaodepr_LostFocus()
    TxtVrCorrecaoDepr.BackColor = &H80000005
    If Len(TxtVrCorrecaoDepr) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrCorrecaoDepr: Mascara: TxtVrCorrecaoDepr = MascRet
        CalcularSaldo
    End If
End Sub
Private Sub TxtVrAtual_GotFocus()
    TxtVrAtual.SelStart = 0
    TxtVrAtual.SelLength = Len(TxtVrAtual)
    TxtVrAtual.BackColor = &H80000016
End Sub
Private Sub TxtVrAtual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVrAtual_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrAtual_LostFocus()
    TxtVrAtual.BackColor = &H80000005
    If Len(TxtVrAtual) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVrAtual: Mascara: TxtVrAtual = MascRet
    End If
End Sub
Private Sub TxtUfirAtual_GotFocus()
    TxtUfirAtual.SelStart = 0
    TxtUfirAtual.SelLength = Len(TxtUfirAtual)
    TxtUfirAtual.BackColor = &H80000016
End Sub
Private Sub TxtUfirAtual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUfirAtual_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUfirAtual_LostFocus()
    TxtUfirAtual.BackColor = &H80000005
    If Len(TxtUfirAtual) <> 0 Then
        MascTip = "9999999999#,####": MascCpo = TxtUfirAtual: Mascara: TxtUfirAtual = MascRet
    End If
End Sub
Private Sub TxtCreditoIcms_GotFocus()
    TxtCreditoIcms.SelStart = 0
    TxtCreditoIcms.SelLength = Len(TxtCreditoIcms)
    TxtCreditoIcms.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoIcms_LostFocus()
    TxtCreditoIcms.BackColor = &H80000005
    If Len(TxtCreditoIcms) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtCreditoIcms: Mascara: TxtCreditoIcms = MascRet
    End If
End Sub
Private Sub TxtCreditoIcmsSt_GotFocus()
    TxtCreditoIcmsSt.SelStart = 0
    TxtCreditoIcmsSt.SelLength = Len(TxtCreditoIcmsSt)
    TxtCreditoIcmsSt.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoIcmsSt_LostFocus()
    TxtCreditoIcmsSt.BackColor = &H80000005
    If Len(TxtCreditoIcmsSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtCreditoIcmsSt: Mascara: TxtCreditoIcmsSt = MascRet
    End If
End Sub
Private Sub TxtCreditoIcmsCt_GotFocus()
    TxtCreditoIcmsCt.SelStart = 0
    TxtCreditoIcmsCt.SelLength = Len(TxtCreditoIcmsCt)
    TxtCreditoIcmsCt.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcmsCt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIcmsCt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoIcmsCt_LostFocus()
    TxtCreditoIcmsCt.BackColor = &H80000005
    If Len(TxtCreditoIcmsCt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtCreditoIcmsCt: Mascara: TxtCreditoIcmsCt = MascRet
    End If
End Sub
Private Sub TxtCreditoIcmsDa_GotFocus()
    TxtCreditoIcmsDa.SelStart = 0
    TxtCreditoIcmsDa.SelLength = Len(TxtCreditoIcmsDa)
    TxtCreditoIcmsDa.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcmsDa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIcmsDa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCreditoIcmsDa_LostFocus()
    TxtCreditoIcmsDa.BackColor = &H80000005
    If Len(TxtCreditoIcmsDa) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtCreditoIcmsDa: Mascara: TxtCreditoIcmsDa = MascRet
    End If
End Sub
Private Sub TxtIcmsDifal_GotFocus()
    TxtIcmsDifal.SelStart = 0
    TxtIcmsDifal.SelLength = Len(TxtIcmsDifal)
    TxtIcmsDifal.BackColor = &H80000016
End Sub
Private Sub TxtIcmsDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsDifal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsDifal_LostFocus()
    TxtIcmsDifal.BackColor = &H80000005
    If Len(TxtIcmsDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsDifal: Mascara: TxtIcmsDifal = MascRet
    End If
End Sub
Private Sub TxtCiapInicial_DblClick()
    If (Opcao = "I" Or Opcao = "A") And (TxtCiapInicial = "" Or Val(TxtCiapInicial) = 0) Then
        TxtCiapInicial = TxtAquisicao
    End If
End Sub
Private Sub TxtCiapInicial_GotFocus()
    If (Opcao = "I" Or Opcao = "A") And (TxtCiapInicial = "" Or Val(TxtCiapInicial) = 0) Then
        TxtCiapInicial = TxtAquisicao
    End If
    TxtCiapInicial.SelStart = 0
    TxtCiapInicial.SelLength = Len(TxtCiapInicial)
    TxtCiapInicial.BackColor = &H80000016
End Sub
Private Sub TxtCiapInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiapInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCiapInicial_LostFocus()
    TxtCiapInicial.BackColor = &H80000005
    If Len(TxtCiapInicial) <> 0 Then
        Set Foco = Me.TxtCiapInicial
        MascTip = "##/##/####": MascCpo = TxtCiapInicial: Mascara: TxtCiapInicial = MascRet
        If TxtAquisicao <> "" Then
            If CDate(TxtCiapInicial) < CDate(TxtAquisicao) Then
               TxtCiapInicial.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtCiapFinal_DblClick()
    If (Opcao = "I" Or Opcao = "A") Then
        TxtCiapFinal = MDataUlt(MDataPrx(TxtCiapInicial, MVal(TxtParcela) - 1))
    End If
End Sub
Private Sub TxtCiapFinal_GotFocus()
    If (Opcao = "I" Or Opcao = "A") Then
        TxtCiapFinal = MDataUlt(MDataPrx(TxtCiapInicial, MVal(TxtParcela) - 1))
    End If
    TxtCiapFinal.SelStart = 0
    TxtCiapFinal.SelLength = Len(TxtCiapFinal)
    TxtCiapFinal.BackColor = &H80000016
End Sub
Private Sub TxtCiapFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiapFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCiapFinal_LostFocus()
    TxtCiapFinal.BackColor = &H80000005
    If Len(TxtCiapFinal) <> 0 Then
        Set Foco = Me.TxtCiapFinal
        MascTip = "##/##/####": MascCpo = TxtCiapFinal: Mascara: TxtCiapFinal = MascRet
        If TxtCiapInicial = "" Then
            MsgBox "Data Inicial não preenchida", vbExclamation, "Atenção ! ! !"
            TxtCiapInicial.SetFocus
        End If
        If TxtCiapFinal <> "" Then
            If CDate(TxtCiapFinal) < CDate(TxtCiapInicial) Then
               MsgBox "Data Final menor Data Inicial", vbExclamation, "Atenção ! ! !"
               TxtCiapFinal.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtExtemporaneoInicial_DblClick()
    If (Opcao = "I" Or Opcao = "A") And (TxtExtemporaneoInicial = "" Or Val(TxtExtemporaneoInicial) = 0) Then
        TxtExtemporaneoInicial = TxtAquisicao
    End If

End Sub
Private Sub TxtExtemporaneoInicial_GotFocus()
    If Opcao = "I" And (TxtExtemporaneoInicial = "" Or Val(TxtExtemporaneoInicial) = 0) Then
        TxtExtemporaneoInicial = TxtAquisicao
    End If
    TxtExtemporaneoInicial.SelStart = 0
    TxtExtemporaneoInicial.SelLength = Len(TxtExtemporaneoInicial)
    TxtExtemporaneoInicial.BackColor = &H80000016
End Sub
Private Sub TxtExtemporaneoInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtExtemporaneoInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtExtemporaneoInicial_LostFocus()
    TxtExtemporaneoInicial.BackColor = &H80000005
    If Len(TxtExtemporaneoInicial) <> 0 Then
        Set Foco = Me.TxtExtemporaneoInicial
        MascTip = "##/##/####": MascCpo = TxtExtemporaneoInicial: Mascara: TxtExtemporaneoInicial = MascRet
        If TxtAquisicao <> "" Then
            If CDate(TxtExtemporaneoInicial) < CDate(TxtAquisicao) Then
                MsgBox "Data Inicial menor Data Aquisição", vbExclamation, "Atenção ! ! !"
               TxtExtemporaneoInicial.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtExtemporaneoFinal_DblClick()
    If (Opcao = "I" Or Opcao = "A") And (TxtExtemporaneoFinal = "" Or Val(TxtExtemporaneoFinal) = 0) Then
        TxtCiapEscrituracao = MDataUlt(TblWorkEmp("Data"))
        TxtExtemporaneoFinal = MDataUlt(MDataAnt(TblWorkEmp("Data")))
        Msg = MsgBox("Ajustar Data Inicial 48 meses Anterior ???", vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            TxtExtemporaneoInicial = MDataPri(MDataMesAnt(TxtExtemporaneoFinal, 48))
        End If
    End If
End Sub
Private Sub TxtExtemporaneoFinal_GotFocus()
    TxtExtemporaneoFinal.SelStart = 0
    TxtExtemporaneoFinal.SelLength = Len(TxtExtemporaneoFinal)
    TxtExtemporaneoFinal.BackColor = &H80000016
End Sub
Private Sub TxtExtemporaneoFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtExtemporaneoFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtExtemporaneoFinal_LostFocus()
    TxtExtemporaneoFinal.BackColor = &H80000005
    If Len(TxtExtemporaneoFinal) <> 0 Then
        Set Foco = Me.TxtExtemporaneoFinal
        MascTip = "##/##/####": MascCpo = TxtExtemporaneoFinal: Mascara: TxtExtemporaneoFinal = MascRet
        If TxtExtemporaneoInicial = "" Then
            MsgBox "Data Inicial não preenchida", vbExclamation, "Atenção ! ! !"
            TxtExtemporaneoInicial.SetFocus
        End If
        If TxtExtemporaneoFinal <> "" Then
            If CDate(TxtExtemporaneoFinal) < CDate(TxtExtemporaneoInicial) Then
               MsgBox "Data Final menor Data Inicial", vbExclamation, "Atenção ! ! !"
               TxtExtemporaneoFinal.SetFocus
            End If
            If MDataAtu(TxtCiapEscrituracao) <> MDataPrx(TxtExtemporaneoFinal) Then
               MsgBox "Data Final tem que ser mês anterior da Escrituração", vbExclamation, "Atenção ! ! !"
               TxtExtemporaneoFinal.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtCiapEscrituracao_DblClick()
    If (Opcao = "I" Or Opcao = "A") And (TxtCiapEscrituracao = "" Or Val(TxtCiapEscrituracao) = 0) Then
        TxtCiapEscrituracao = TblWorkEmp("Data")
    End If
End Sub
Private Sub TxtCiapEscrituracao_GotFocus()
    If Opcao = "I" And (TxtCiapEscrituracao = "" Or Val(TxtCiapEscrituracao) = 0) Then
        TxtCiapEscrituracao = TblWorkEmp("Data")
    End If
    TxtCiapEscrituracao.SelStart = 0
    TxtCiapEscrituracao.SelLength = Len(TxtCiapEscrituracao)
    TxtCiapEscrituracao.BackColor = &H80000016
End Sub
Private Sub TxtCiapEscrituracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiapEscrituracao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCiapEscrituracao_LostFocus()
    TxtCiapEscrituracao.BackColor = &H80000005
    If Len(TxtCiapEscrituracao) <> 0 Then
        Set Foco = Me.TxtCiapEscrituracao
        MascTip = "##/##/####": MascCpo = TxtCiapEscrituracao: Mascara: TxtCiapEscrituracao = MascRet
        If TxtCiapInicial <> "" Then
            If CDate(TxtCiapEscrituracao) < CDate(TxtCiapInicial) Then
               TxtCiapEscrituracao = TxtCiapInicial
               TxtCiapEscrituracao.SetFocus
            End If
        End If
        If TxtCiapFinal <> "" Then
            If CDate(TxtCiapEscrituracao) > CDate(TxtCiapFinal) Then
               TxtCiapEscrituracao = TxtCiapFinal
               TxtCiapEscrituracao.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtCiapInicialParcela_GotFocus()
    '************************************************************************************************
    For Ames = 0 To MVal(TxtParcela) - 1
        If Format(MDataMesPrx(TxtCiapInicial, Ames), "MMYY") = Format(TxtCiapEscrituracao, "MMYY") Then Exit For
    Next Ames
    '************************************************************************************************
    TxtCiapInicialParcela = PFormat(Ames + 1, "##")
    '************************************************************************************************
    TxtCiapInicialParcela.SelStart = 0
    TxtCiapInicialParcela.SelLength = Len(TxtCiapInicialParcela)
    TxtCiapInicialParcela.BackColor = &H80000016
End Sub
Private Sub TxtCiapInicialParcela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiapInicialParcela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCiapInicialParcela_LostFocus()
    TxtCiapInicialParcela.BackColor = &H80000005
    If Len(TxtCiapInicialParcela) <> 0 Then
        MascTip = "##": MascCpo = TxtCiapInicialParcela: Mascara: TxtCiapInicialParcela = MascRet
        If TxtCiapInicialParcela > TxtParcela Then TxtCiapInicialParcela = TxtParcela
    End If
End Sub
Private Sub TxtParcela_Change()
    If TxtParcela = "" Then
        TxtCiapInicial = ""
        TxtCiapFinal = ""
        TxtCiapEscrituracao = ""
        TxtCiapInicialParcela = ""
        TxtExtemporaneoInicial = ""
        TxtExtemporaneoFinal = ""
    End If
    '*******************************************************************************************************
    TxtCiapInicial.Enabled = False
    TxtCiapFinal.Enabled = False
    TxtCiapEscrituracao.Enabled = False
    TxtCiapInicialParcela.Enabled = False
    TxtExtemporaneoInicial.Enabled = False
    TxtExtemporaneoFinal.Enabled = False
    '*******************************************************************************************************
    TxtCiapInicial.Locked = True
    TxtCiapFinal.Locked = True
    TxtCiapEscrituracao.Locked = True
    TxtCiapInicialParcela.Locked = True
    TxtExtemporaneoInicial.Locked = True
    TxtExtemporaneoFinal.Locked = True
    '*******************************************************************************************************
    If Len(TxtParcela) <> 2 Then Exit Sub
    If TxtParcela = "24" Or TxtParcela = "48" Then
        '*******************************************************************************************************
        TxtCiapInicial.Enabled = True
        TxtCiapFinal.Enabled = True
        TxtCiapEscrituracao.Enabled = True
        TxtCiapInicialParcela.Enabled = True
        TxtExtemporaneoInicial.Enabled = True
        TxtExtemporaneoFinal.Enabled = True
        '*******************************************************************************************************
        TxtCiapInicial.Locked = False
        TxtCiapFinal.Locked = False
        TxtCiapEscrituracao.Locked = False
        TxtCiapInicialParcela.Locked = False
        TxtExtemporaneoInicial.Locked = False
        TxtExtemporaneoFinal.Locked = False
        '*******************************************************************************************************
    End If
End Sub
Private Sub TxtParcela_GotFocus()
    TxtParcela.SelStart = 0
    TxtParcela.SelLength = Len(TxtParcela)
    TxtParcela.BackColor = &H80000016
End Sub
Private Sub TxtParcela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParcela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtParcela_LostFocus()
    TxtParcela.BackColor = &H80000005
    If Len(TxtParcela) <> 0 Then
        MascTip = "##": MascCpo = TxtParcela: Mascara: TxtParcela = MascRet
        If Not (TxtParcela = "24" Or TxtParcela = "48") Then TxtParcela.SetFocus
    End If
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProduto) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtProduto: Mascara: TxtProduto = MascRet
        DescricaoProduto
    End If
End Sub
Private Sub DescricaoProduto()
    On Error Resume Next
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProduto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProdutoDescricao.Caption = TblCons("Nome")
    Else
        LblProdutoDescricao.Caption = ""
        If TxtProduto <> "" Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVinculo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtVinculo.SelStart = 0
    TxtVinculo.SelLength = Len(TxtVinculo)
    TxtVinculo.BackColor = &H80000016
End Sub
Private Sub TxtVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        If TxtVinculo = "" Then TxtVinculo = TxtRegistro: DescricaoVinculo
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtVinculo
        FrmGridCafBens.Show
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVinculo_LostFocus()
    TxtVinculo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtVinculo) <> 0 Then
        MascTip = "#######-##": MascCpo = TxtVinculo: Mascara: TxtVinculo = MascRet
        DescricaoVinculo
    End If
End Sub
Private Sub DescricaoVinculo()
    If TxtRegistro = TxtVinculo Then
        LblVinculoDescricao.Caption = TxtDescricao
        Exit Sub
    End If
    SQL = "SELECT * FROM CafBens WHERE Registro = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblVinculoDescricao.Caption = TblCons("Descricao")
    Else
        LblVinculoDescricao.Caption = ""
        If TxtVinculo <> "" Then
            TabNavegacao.Tab = 3
            MsgBox "Vinculo Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtVinculo = ""
            TxtVinculo.SetFocus
            DoEvents
        End If
    End If
    Set TblCons = Nothing
End Sub
'********************************************************************************************************************************
'************************************************* FORMACAO *********************************************************************
'********************************************************************************************************************************
Private Sub CmdFormacao_GotFocus(Index As Integer)
    ScrollFormacao.Value = 0
    FraFormacaoNavega.Left = 0
End Sub
Private Sub CmdFormacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdFormacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdFormacao(Index).SetFocus
End Sub
Private Sub CmdFormacao_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaFormacaoSel = "" Then ColunaFormacaoSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Sequencia As " + DBGridFormacao.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Aquisicao As " + DBGridFormacao.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Documento As " + DBGridFormacao.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Modelo As " + DBGridFormacao.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Serie As " + DBGridFormacao.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.ItemNf As " + DBGridFormacao.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.ValorAquisicao As " + DBGridFormacao.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.CreditoIcms As " + DBGridFormacao.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsSt As " + DBGridFormacao.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsCt As " + DBGridFormacao.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsDa As " + DBGridFormacao.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.IcmsDifal As " + DBGridFormacao.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Fornecedor As " + DBGridFormacao.Columns(12).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.FornecedorNome As " + DBGridFormacao.Columns(13).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Produto As " + DBGridFormacao.Columns(14).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.Descricao As " + DBGridFormacao.Columns(15).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensFormacaoTmp.ChaveNfe As " + DBGridFormacao.Columns(16).DataField + "  " + Chr(13)
        SQL = SQL + " FROM CafBensFormacaoTmp"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaFormacaoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaFormacaoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CafBensFormacaoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY CafBensFormacaoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCafBensFormacao.Close
        On Error GoTo 0
        TblGridCafBensFormacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridFormacao.DataSource = TblGridCafBensFormacao
        If Not (TblGridCafBensFormacao.EOF) Then TblGridCafBensFormacao.MoveFirst
        '************************************************************************************************************************
        CmdFormacaoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridFormacao(0) = "" Then
        On Error Resume Next
        TxtGridFormacao(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        If TxtGridFormacao(0) = "" Then TxtGridFormacao(0).SetFocus: Exit Sub
        If TxtGridFormacao(1) = "" Then TxtGridFormacao(1).SetFocus: Exit Sub
        If TxtGridFormacao(2) = "" Then TxtGridFormacao(2).SetFocus: Exit Sub
        If TxtGridFormacao(3) = "" Then TxtGridFormacao(3).SetFocus: Exit Sub
        If TxtGridFormacao(4) = "" Then TxtGridFormacao(4).SetFocus: Exit Sub
        If TxtGridFormacao(5) = "" Then TxtGridFormacao(5) = "1"
        If TxtGridFormacao(6) = "" Then TxtGridFormacao(6).SetFocus: Exit Sub
        If TxtGridFormacao(7) = "" Then TxtGridFormacao(7) = "0,00"
        If TxtGridFormacao(8) = "" Then TxtGridFormacao(8) = "0,00"
        If TxtGridFormacao(9) = "" Then TxtGridFormacao(9) = "0,00"
        If TxtGridFormacao(10) = "" Then TxtGridFormacao(10) = "0,00"
        If TxtGridFormacao(11) = "" Then TxtGridFormacao(11) = "00000-0"
        If TxtGridFormacao(12) = "" Then TxtGridFormacao(12).SetFocus: Exit Sub
        If TxtGridFormacao(13) = "" Then TxtGridFormacao(13) = "00000-0"
        If TxtGridFormacao(14) = "" Then TxtGridFormacao(14).SetFocus: Exit Sub
        If (TxtGridFormacao(3) = "FE" Or TxtGridFormacao(3) = "55") And TxtGridFormacao(15) = "" Then TxtGridFormacao(15).SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE CafBensFormacaoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridFormacao(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO CafBensFormacaoTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Aquisicao" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "Modelo" + ", " + Chr(13)
        SQL = SQL + "Serie" + ", " + Chr(13)
        SQL = SQL + "ItemNf" + ", " + Chr(13)
        SQL = SQL + "ValorAquisicao" + ", " + Chr(13)
        SQL = SQL + "CreditoIcms" + ", " + Chr(13)
        SQL = SQL + "CreditoIcmsSt" + ", " + Chr(13)
        SQL = SQL + "CreditoIcmsCt" + ", " + Chr(13)
        SQL = SQL + "CreditoIcmsDa" + ", " + Chr(13)
        SQL = SQL + "IcmsDifal" + ", " + Chr(13)
        SQL = SQL + "Fornecedor" + ", " + Chr(13)
        SQL = SQL + "FornecedorNome" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Descricao" + ", " + Chr(13)
        SQL = SQL + "ChaveNfe" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(0)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridFormacao(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(9)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(10)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridFormacao(11)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(12)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(13)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(14)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(15)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridFormacao(16)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayFormacao
    '****************************************************************************************************************************
    For A = 0 To 16
        TxtGridFormacao(A) = ""
    Next A
    TxtGridFormacao(0).SetFocus
End Sub
Private Sub DisplayFormacao()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Sequencia As " + DBGridFormacao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Aquisicao As " + DBGridFormacao.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Documento As " + DBGridFormacao.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Modelo As " + DBGridFormacao.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Serie As " + DBGridFormacao.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.ItemNf As " + DBGridFormacao.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.ValorAquisicao As " + DBGridFormacao.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.CreditoIcms As " + DBGridFormacao.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsSt As " + DBGridFormacao.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsCt As " + DBGridFormacao.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsDa As " + DBGridFormacao.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.IcmsDifal As " + DBGridFormacao.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Fornecedor As " + DBGridFormacao.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.FornecedorNome As " + DBGridFormacao.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Produto As " + DBGridFormacao.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.Descricao As " + DBGridFormacao.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensFormacaoTmp.ChaveNfe As " + DBGridFormacao.Columns(16).DataField + "  " + Chr(13)
    SQL = SQL + " FROM CafBensFormacaoTmp"
    SQL = SQL + " ORDER BY CafBensFormacaoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCafBensFormacao.Close
    On Error GoTo 0
    TblGridCafBensFormacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFormacao.DataSource = TblGridCafBensFormacao
    If Not (TblGridCafBensFormacao.EOF) Then TblGridCafBensFormacao.MoveLast
    '****************************************************************************************************************************
    CmdFormacaoScroll.Min = 1
    If TblGridCafBensFormacao.RecordCount > 2 Then
        CmdFormacaoScroll.Max = TblGridCafBensFormacao.RecordCount
    Else
        CmdFormacaoScroll.Max = 2
    End If
    CmdFormacaoScroll.Value = CmdFormacaoScroll.Max
    '****************************************************************************************************************************
     If ChkEmFormacao.Value = True Then
        SQL = " SELECT SUM(NVL(ValorAquisicao,0))," + Chr(13)
        SQL = SQL + " SUM(NVL(CreditoIcms,0))," + Chr(13)
        SQL = SQL + " SUM(NVL(CreditoIcmsSt,0))," + Chr(13)
        SQL = SQL + " SUM(NVL(CreditoIcmsCt,0))," + Chr(13)
        SQL = SQL + " SUM(NVL(CreditoIcmsDa,0))," + Chr(13)
        SQL = SQL + " SUM(NVL(IcmsDifal,0))" + Chr(13)
        SQL = SQL + " FROM CafBensFormacaoTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtVrBase = MFormat(MVal(TblCons(0)), "999999999999#,##")
        TxtVrBaseCompl = TxtVrBase
        TxtUfirBase = MFormat(MVal(TxtVrBase) / MVal(TxtVrUfirBase), "9999999999#,####")
        TxtUfirBaseCompl = TxtUfirBase
        TxtCreditoIcms = MFormat(MVal(TblCons(1)), "999999999999#,##")
        TxtCreditoIcmsCompl = TxtCreditoIcms
        TxtCreditoIcmsSt = MFormat(MVal(TblCons(2)), "999999999999#,##")
        TxtCreditoIcmsStCompl = TxtCreditoIcmsSt
        TxtCreditoIcmsCt = MFormat(MVal(TblCons(3)), "999999999999#,##")
        TxtCreditoIcmsCtCompl = TxtCreditoIcmsCt
        TxtCreditoIcmsDa = MFormat(MVal(TblCons(4)), "999999999999#,##")
        TxtCreditoIcmsDaCompl = TxtCreditoIcmsDa
        TxtIcmsDifal = MFormat(MVal(TblCons(5)), "999999999999#,##")
        TxtIcmsDifalCompl = TxtIcmsDifal
        Set TblCons = Nothing
'    Else
'        TxtVrBaseCompl = ""
'        TxtUfirBaseCompl = ""
'        TxtCreditoIcmsCompl = ""
'        TxtCreditoIcmsStCompl = ""
'        TxtCreditoIcmsCtCompl = ""
'        TxtCreditoIcmsDaCompl = ""
'        TxtIcmsDifalCompl = ""
     End If
    '****************************************************************************************************************************
End Sub
Private Sub CmdFormacaoFirst_Click()
    On Error Resume Next
    If Not (TblGridCafBensFormacao.EOF) Then TblGridCafBensFormacao.MoveFirst
    CmdFormacaoFirst.SetFocus
    '****************************************************************************************************************************
    CmdFormacaoScroll.Min = 1
    CmdFormacaoScroll.Value = 1
    CmdFormacaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdFormacaoPrevious_Click()
    On Error Resume Next
    If Not TblGridCafBensFormacao.BOF Then TblGridCafBensFormacao.MovePrevious
    If DBGridFormacao.Row < 0 Then TblGridCafBensFormacao.MoveFirst
    CmdFormacaoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdFormacaoScroll.Value > CmdFormacaoScroll.Min Then CmdFormacaoScroll.Value = CmdFormacaoScroll.Value - 1
    CmdFormacaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdFormacaoNext_Click()
    On Error Resume Next
    If Not TblGridCafBensFormacao.EOF Then TblGridCafBensFormacao.MoveNext
    If DBGridFormacao.Row < 0 Then TblGridCafBensFormacao.MoveLast
    CmdFormacaoNext.SetFocus
    '****************************************************************************************************************************
    If CmdFormacaoScroll.Value > CmdFormacaoScroll.Min Then CmdFormacaoScroll.Value = CmdFormacaoScroll.Value + 1
    CmdFormacaoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdFormacaoLast_Click()
    On Error Resume Next
    If Not (TblGridCafBensFormacao.EOF) Then TblGridCafBensFormacao.MoveLast
    CmdFormacaoLast.SetFocus
    '****************************************************************************************************************************
    CmdFormacaoScroll.Min = 1
    CmdFormacaoScroll.Value = CmdFormacaoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdFormacaoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCafBensFormacao.EOF) Then TblGridCafBensFormacao.MoveFirst
    For A = 1 To CmdFormacaoScroll.Value - 1
        If Not TblGridCafBensFormacao.EOF Then TblGridCafBensFormacao.MoveNext
    Next A
    If DBGridFormacao.Row < 0 Then TblGridCafBensFormacao.MoveLast
    CmdFormacaoDisp
End Sub
Private Sub CmdFormacaoDisp()
    On Error Resume Next
    ColunaFormacaoSel = DBGridFormacao.Columns(DBGridFormacao.SelStartCol).DataField
    CmdFormacao(2).ToolTipText = "Classificar por " + ColunaFormacaoSel
    On Error Resume Next
    For A = 0 To 16
        TxtGridFormacao(A) = DBGridFormacao.Columns(A)
    Next A
End Sub
Private Sub DBGridFormacao_SelChange(Cancel As Integer)
    On Error Resume Next
    If MDataInv(Format(DBGridFormacao.Columns(1), "MMYY")) < MDataInv(Format(TblWorkEmp("Data"), "MMYY")) Then
       MsgBox "Data Aquisição menor que a  Data Corrente !!!", vbExclamation, "Atenção  ! ! !"
       Exit Sub
    End If
    ColunaFormacaoSel = DBGridFormacao.Columns(DBGridFormacao.SelStartCol).DataField
    CmdFormacao(2).ToolTipText = "Classificar por " + ColunaFormacaoSel
    On Error Resume Next
    For A = 0 To 16
        TxtGridFormacao(A) = DBGridFormacao.Columns(A)
    Next A
    TxtGridFormacao(0).SetFocus
End Sub
Private Sub TxtGridFormacao_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridFormacao(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridFormacao(Index) = "" Or Val(TxtGridFormacao(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM CafBensFormacaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridFormacao(0) = MFormat(Sequencial, "#####")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM CafBensFormacaoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridFormacao(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 10 Or Index = 12 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 3 Or Index = 4 Then
        TxtGridFormacao(Index).MaxLength = 2
    End If
    If Index = 15 Then
        TxtGridFormacao(Index).MaxLength = 44
    End If
    '****************************************************************************************************************************
    TxtGridFormacao(Index).SelStart = 0
    TxtGridFormacao(Index).SelLength = Len(TxtGridFormacao(Index))
    TxtGridFormacao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridFormacao(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollFormacao.Value = ScrollPosicao
    FraFormacaoNavega.Left = -ScrollFormacao.Value
End Sub
Private Sub TxtGridFormacao_DblClick(Index As Integer)
    If Index = 1 Then
        If (TxtGridFormacao(Index) = "" Or Val(TxtGridFormacao(Index)) = 0) Then
            TxtGridFormacao(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
End Sub
Private Sub TxtGridFormacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 12 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridFormacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridFormacao(Index)
            FrmGridCadFornecedor.Show
        End If
    End If
    If Index = 14 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridFormacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridFormacao(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridFormacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridFormacao(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 12 Then TxtGridFormacao(14).SetFocus: Exit Sub
        If Index = 14 Then TxtGridFormacao(15).SetFocus: Exit Sub
        If Index = 16 Then
            CmdFormacao(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 4 Then
       If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridFormacao_LostFocus(Index As Integer)
    Dim Masc(16) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "##/##/####"              'Aquisicao
    Masc(2) = ""                        'Documento
    Masc(3) = ""                        'Modelo
    Masc(4) = ""                        'Serie
    Masc(5) = "99#"                     'ItemNf
    Masc(6) = "99999999#,##"            'ValorAquisicao
    Masc(7) = "99999999#,##"            'CreditoIcms
    Masc(8) = "99999999#,##"            'CreditoIcmsSt
    Masc(9) = "99999999#,##"            'CreditoIcmsCt
    Masc(10) = "99999999#,##"           'CreditoIcmsDa
    Masc(11) = "99999999#,##"           'IcmsDifal
    Masc(12) = "#####-#"                'Fornecedor
    Masc(13) = ""                       'FornecedorNome
    Masc(14) = "#####-#"                'Produto
    Masc(15) = ""                       'Descricao
    Masc(16) = ""                       'ChaveNfe
    TxtGridFormacao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridFormacao(0) = "" And FocoPoint = False Then
        For A = 0 To 16
            TxtGridFormacao(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridFormacao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            TxtGridFormacao(Index) = PFormat(TxtGridFormacao(Index), MascTip)
            If Index = 1 Then
                TxtGridFormacao(Index) = MFormatDH(TxtGridFormacao(Index), "##/##/####", False)
                If (IsDate(TxtGridFormacao(Index)) = False) Or CDate(TxtGridFormacao(Index)) < CDate(TxtAquisicao) Or CDate(TxtGridFormacao(Index)) > CDate(Date) Then
                    MsgBox "Data Invalida ou menor aquisição ou maior que hoje", vbExclamation, "Atenção ! ! !"
                    TxtGridFormacao(Index).SelStart = 0
                    TxtGridFormacao(Index).SelLength = Len(TxtGridFormacao(Index))
                    TxtGridFormacao(Index).BackColor = &H80000016
                    TabNavegacao.Tab = 1
                    TxtGridFormacao(Index).SetFocus
                    DoEvents
                    Exit Sub
                End If
            End If
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Sequencia As " + DBGridFormacao.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Aquisicao As " + DBGridFormacao.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Documento As " + DBGridFormacao.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Modelo As " + DBGridFormacao.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Serie As " + DBGridFormacao.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.ItemNf As " + DBGridFormacao.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.ValorAquisicao As " + DBGridFormacao.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.CreditoIcms As " + DBGridFormacao.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsSt As " + DBGridFormacao.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsCt As " + DBGridFormacao.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.CreditoIcmsDa As " + DBGridFormacao.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.IcmsDifal As " + DBGridFormacao.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Fornecedor As " + DBGridFormacao.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.FornecedorNome As " + DBGridFormacao.Columns(13).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Produto As " + DBGridFormacao.Columns(14).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.Descricao As " + DBGridFormacao.Columns(15).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensFormacaoTmp.ChaveNfe As " + DBGridFormacao.Columns(16).DataField + "  " + Chr(13)
            SQL = SQL + " FROM  CafBensFormacaoTmp"
            SQL = SQL + " WHERE CafBensFormacaoTmp.Sequencia = " + MSqlStr(TxtGridFormacao(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 16
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridFormacao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridFormacao(A): Mascara: TxtGridFormacao(A) = MascRet
                        End If
                    Else
                        TxtGridFormacao(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        '****************************************************************************************************************************
        If Index = 0 Then
            CafBensFormacaoTmp_Fornecedor = TxtGridFormacao(10)
            CafBensFormacaoTmp_Produto = TxtGridFormacao(12)
        End If
        '****************************************************************************************************************************
        If Index = 1 Then
            If MDataInv(Format(TxtGridFormacao(1), "MMYY")) < MDataInv(Format(TblWorkEmp("Data"), "MMYY")) Then
                MsgBox "Data Aquisição menor que a  Data Corrente !!!", vbExclamation, "Atenção  ! ! !"
                TxtGridFormacao(1).SetFocus
                Exit Sub
            End If
        End If
        If Index = 12 And TxtGridFormacao(12) <> "" Then
                TxtGridFormacao(11) = PFormat(TxtGridFormacao(12), "#####-#")
                SQL = "SELECT Codigo,Razao FROM CadFornecedor WHERE Codigo= " + MSqlStr(TxtGridFormacao(12))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "Fornecedor Não Cadastrado", vbExclamation, "Atenção ! ! !"
                    Set TblCons = Nothing
                Else
                    If CafBensFormacaoTmp_Fornecedor <> TxtGridFormacao(Index) Then
                       TxtGridFormacao(Index + 1) = TblCons("Razao")
                    End If
                    CafBensFormacaoTmp_Fornecedor = TxtGridFormacao(Index)
                End If
        End If
        If Index = 14 And TxtGridFormacao(14) <> "" Then
                TxtGridFormacao(14) = PFormat(TxtGridFormacao(14), "#####-#")
                SQL = "SELECT Codigo,NomeComplementar FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridFormacao(14))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção ! ! !"
                    Set TblCons = Nothing
                Else
                    If CafBensFormacaoTmp_Produto <> TxtGridFormacao(Index) Then
                       TxtGridFormacao(Index + 1) = TblCons("NomeComplementar")
                    End If
                    CafBensFormacaoTmp_Produto = TxtGridFormacao(Index)
                End If
        End If
        If Index = 16 Then
            If Len(TxtGridFormacao(Index)) = 0 And Not (TxtGridFormacao(3) = "FE" Or TxtGridFormacao(3) = "55") Then
               Exit Sub
            End If
            If Len(TxtGridFormacao(Index)) <> 0 And Not (TxtGridFormacao(3) = "FE" Or TxtGridFormacao(3) = "55") Then
                    MsgBox "Especie de Documento não Admite ChaveNFe !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridFormacao(Index).SetFocus
                    Exit Sub
            End If
            If Len(TxtGridFormacao(Index)) = 0 And (TxtGridFormacao(3) = "FE" Or TxtGridFormacao(3) = "55") Then
                    MsgBox "Especie de Documento Obriga a ChaveNFe !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridFormacao(3).SetFocus
                    Exit Sub
            End If
            If (TxtGridFormacao(3) = "FE" Or TxtGridFormacao(3) = "55") Then
                If Len(TxtGridFormacao(Index)) <> 0 And Len(TxtGridFormacao(Index)) <> 44 Then
                    MsgBox "Quantidade de Digitos Inválido !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridFormacao(Index).SetFocus
                    Exit Sub
                End If
                If MVal(Mid(TxtGridFormacao(Index), 26, 9)) <> MVal(TxtGridFormacao(2)) Then
                    MsgBox "Chave NFE não é deste documento !!!", vbExclamation, "Atenção  ! ! !"
                    TxtDocumento.SetFocus
                    Exit Sub
                End If
                ChaveAcesso = Left(TxtGridFormacao(Index), 43)
                Tamanho# = Len(ChaveAcesso)
                B$ = Right("4329876543298765432987654329876543298765432", Tamanho#)
                C# = 0
                For A = 1 To Tamanho#
                    H# = Val(Mid(ChaveAcesso, A, 1)) * Val(Mid(B$, A, 1))
                    C# = C# + H#
                Next A
                d# = C# Mod 11
                If d# = 0 Or d# = 1 Then
                    E# = 0
                Else
                    E# = 11 - d#
                End If
                DacKey = Right(Str$(E#), 1)
                If MVal(Right(TxtGridFormacao(Index), 1)) <> MVal(DacKey) Then
                    MsgBox "DAC da Chave NFE não confere !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridFormacao(Index).SetFocus
                    Exit Sub
                End If
            End If
        End If
    End If
End Sub
'********************************************************************************************************************************
'************************************************* EMPENHO **********************************************************************
'********************************************************************************************************************************
Private Sub CmdEmpenho_GotFocus(Index As Integer)
    ScrollEmpenho.Value = 0
    FraEmpenhoNavega.Left = 0
End Sub
Private Sub CmdEmpenho_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdEmpenho_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdEmpenho(Index).SetFocus
End Sub
Private Sub CmdEmpenho_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaEmpenhoSel = "" Then ColunaEmpenhoSel = "Sequencia"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.Sequencia As " + DBGridEmpenho.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.Movimento As " + DBGridEmpenho.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.Documento As " + DBGridEmpenho.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.Quantidade As " + DBGridEmpenho.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.CCusto As " + DBGridEmpenho.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CadCCusto.Nome As " + DBGridEmpenho.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " CafBensEmpenhoTmp.Observacao As " + DBGridEmpenho.Columns(6).DataField + "   " + Chr(13)
        SQL = SQL + " FROM CafBensEmpenhoTmp,CadCCusto"
        SQL = SQL + " WHERE CafBensEmpenhoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaEmpenhoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaEmpenhoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CafBensEmpenhoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY CafBensEmpenhoTmp.Sequencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCafBensEmpenho.Close
        On Error GoTo 0
        TblGridCafBensEmpenho.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridEmpenho.DataSource = TblGridCafBensEmpenho
        If Not (TblGridCafBensEmpenho.EOF) Then TblGridCafBensEmpenho.MoveFirst
        '************************************************************************************************************************
        CmdEmpenhoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridEmpenho(0) = "" Then
        TxtGridEmpenho(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        If TxtGridEmpenho(0) = "" Then TxtGridEmpenho(0).SetFocus: Exit Sub
        If TxtGridEmpenho(1) = "" Then TxtGridEmpenho(1).SetFocus: Exit Sub
        If TxtGridEmpenho(2) = "" Then TxtGridEmpenho(2).SetFocus: Exit Sub
        If MVal(TxtGridEmpenho(3)) = 0 Then TxtGridEmpenho(3) = "1"
        If TxtGridEmpenho(4) = "" Then TxtGridEmpenho(4).SetFocus: Exit Sub
        If TxtGridEmpenho(5) = "" Then TxtGridEmpenho(5).SetFocus: Exit Sub
        'If TxtGridEmpenho(6) = "" Then TxtGridEmpenho(6).SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE CafBensEmpenhoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Sequencia = " + MSqlStr(TxtGridEmpenho(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        '************************************************************************************************************************
        SQL = "SELECT SUM(Quantidade) FROM CafBensEmpenhoTmp WHERE Sequencia <> " + MSqlStr(TxtGridEmpenho(0))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtFatorDistribuido = MVal(TblCons(0)) + MVal(TxtGridEmpenho(3))
        Set TblCons = Nothing
        '************************************************************************************************************************
        If MVal(TxtFatorDistribuido) > MVal(TxtFatorDisp) Then
            MsgBox "Quantidade Superior a Original", vbExclamation, "Atenção ! ! !"
            TxtGridEmpenho(3).SetFocus
            Exit Sub
        End If
        '************************************************************************************************************************
        SQL = "INSERT INTO CafBensEmpenhoTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "Movimento" + ", " + Chr(13)
        SQL = SQL + "Documento" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Observacao" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEmpenho(0)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridEmpenho(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEmpenho(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridEmpenho(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEmpenho(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridEmpenho(6)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayEmpenho
    '****************************************************************************************************************************
    For A = 0 To 6
        TxtGridEmpenho(A) = ""
    Next A
    TxtGridEmpenho(0).SetFocus
End Sub
Private Sub DisplayEmpenho()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.Sequencia As " + DBGridEmpenho.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.Movimento As " + DBGridEmpenho.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.Documento As " + DBGridEmpenho.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.Quantidade As " + DBGridEmpenho.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.CCusto As " + DBGridEmpenho.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome As " + DBGridEmpenho.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " CafBensEmpenhoTmp.Observacao As " + DBGridEmpenho.Columns(6).DataField + "   " + Chr(13)
    SQL = SQL + " FROM CafBensEmpenhoTmp,CadCCusto"
    SQL = SQL + " WHERE CafBensEmpenhoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CafBensEmpenhoTmp.Sequencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCafBensEmpenho.Close
    On Error GoTo 0
    TblGridCafBensEmpenho.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEmpenho.DataSource = TblGridCafBensEmpenho
    If Not (TblGridCafBensEmpenho.EOF) Then TblGridCafBensEmpenho.MoveLast
    '****************************************************************************************************************************
    CmdEmpenhoScroll.Min = 1
    If TblGridCafBensEmpenho.RecordCount > 2 Then
        CmdEmpenhoScroll.Max = TblGridCafBensEmpenho.RecordCount
    Else
        CmdEmpenhoScroll.Max = 2
    End If
    CmdEmpenhoScroll.Value = CmdEmpenhoScroll.Max
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Quantidade) FROM CafBensEmpenhoTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtFatorDistribuido = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpenhoFirst_Click()
    On Error Resume Next
    If Not (TblGridCafBensEmpenho.EOF) Then TblGridCafBensEmpenho.MoveFirst
    CmdEmpenhoFirst.SetFocus
    '****************************************************************************************************************************
    CmdEmpenhoScroll.Min = 1
    CmdEmpenhoScroll.Value = 1
    CmdEmpenhoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpenhoPrevious_Click()
    On Error Resume Next
    If Not TblGridCafBensEmpenho.BOF Then TblGridCafBensEmpenho.MovePrevious
    If DBGridEmpenho.Row < 0 Then TblGridCafBensEmpenho.MoveFirst
    CmdEmpenhoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdEmpenhoScroll.Value > CmdEmpenhoScroll.Min Then CmdEmpenhoScroll.Value = CmdEmpenhoScroll.Value - 1
    CmdEmpenhoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpenhoNext_Click()
    On Error Resume Next
    If Not TblGridCafBensEmpenho.EOF Then TblGridCafBensEmpenho.MoveNext
    If DBGridEmpenho.Row < 0 Then TblGridCafBensEmpenho.MoveLast
    CmdEmpenhoNext.SetFocus
    '****************************************************************************************************************************
    If CmdEmpenhoScroll.Value > CmdEmpenhoScroll.Min Then CmdEmpenhoScroll.Value = CmdEmpenhoScroll.Value + 1
    CmdEmpenhoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpenhoLast_Click()
    On Error Resume Next
    If Not (TblGridCafBensEmpenho.EOF) Then TblGridCafBensEmpenho.MoveLast
    CmdEmpenhoLast.SetFocus
    '****************************************************************************************************************************
    CmdEmpenhoScroll.Min = 1
    CmdEmpenhoScroll.Value = CmdEmpenhoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpenhoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCafBensEmpenho.EOF) Then TblGridCafBensEmpenho.MoveFirst
    For A = 1 To CmdEmpenhoScroll.Value - 1
        If Not TblGridCafBensEmpenho.EOF Then TblGridCafBensEmpenho.MoveNext
    Next A
    If DBGridEmpenho.Row < 0 Then TblGridCafBensEmpenho.MoveLast
    CmdEmpenhoDisp
End Sub
Private Sub CmdEmpenhoDisp()
    On Error Resume Next
    ColunaEmpenhoSel = DBGridEmpenho.Columns(DBGridEmpenho.SelStartCol).DataField
    CmdEmpenho(2).ToolTipText = "Classificar por " + ColunaEmpenhoSel
    On Error Resume Next
    For A = 0 To 6
        TxtGridEmpenho(A) = DBGridEmpenho.Columns(A)
    Next A
End Sub
Private Sub DBGridEmpenho_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaEmpenhoSel = DBGridEmpenho.Columns(DBGridEmpenho.SelStartCol).DataField
    CmdEmpenho(2).ToolTipText = "Classificar por " + ColunaEmpenhoSel
    On Error Resume Next
    For A = 0 To 6
        TxtGridEmpenho(A) = DBGridEmpenho.Columns(A)
    Next A
    TxtGridEmpenho(0).SetFocus
End Sub
Private Sub TxtGridEmpenho_GotFocus(Index As Integer)
    If Index = 0 Then
        TxtGridEmpenho(0).ToolTipText = "Sequencial automático - Branquear para sair"
        If (TxtGridEmpenho(Index) = "" Or Val(TxtGridEmpenho(Index)) = 0) Then
            SQL = "SELECT Max(Sequencia) FROM CafBensEmpenhoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Sequencial = 1
            Else
                Sequencial = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridEmpenho(0) = MFormat(Sequencial, "#####")
            '********************************************************************************************************************
            SQL = "SELECT Max(Sequencia) FROM CafBensEmpenhoTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                If Sequencia < TblCons(0) + 1 Then
                    Sequencia = TblCons(0) + 1
                    TxtGridEmpenho(0) = MFormat(Sequencial, "#####")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtGridEmpenho(Index).SelStart = 0
    TxtGridEmpenho(Index).SelLength = Len(TxtGridEmpenho(Index))
    TxtGridEmpenho(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridEmpenho(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollEmpenho.Value = ScrollPosicao
    FraEmpenhoNavega.Left = -ScrollEmpenho.Value
End Sub
Private Sub TxtGridEmpenho_DblClick(Index As Integer)
    '****************************************************************************************************************************
    If Index = 1 Then
        If (TxtGridEmpenho(Index) = "" Or Val(TxtGridEmpenho(Index)) = 0) Then
            TxtGridEmpenho(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub TxtGridEmpenho_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 4 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridEmpenho(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridEmpenho(Index)
            FrmGridCadCCusto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridEmpenho_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        'If Index = 0 And TxtGridEmpenho(0) = "" Then TabNavegacao.Tab = TabNavegacao.Tab + 1: CmdProximoTab(0).SetFocus: Exit Sub
        If Index = 0 And TxtGridEmpenho(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 4 Then TxtGridEmpenho(6).SetFocus: Exit Sub
        If Index = 6 Then
            CmdEmpenho(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 4 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridEmpenho_LostFocus(Index As Integer)
    Dim Masc(6) As String
    Masc(0) = "#####"                   'Sequencia
    Masc(1) = "##/##/####"              'Movimento
    Masc(2) = ""                        'Documento
    Masc(3) = ""                        'Quantidade
    Masc(4) = "#####"                   'CCusto
    Masc(5) = ""                        'Nome
    Masc(6) = ""                        'Observacao
    TxtGridEmpenho(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridEmpenho(0) = "" And FocoPoint = False Then
        For A = 0 To 6
            TxtGridEmpenho(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridEmpenho(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridEmpenho(Index): Mascara: TxtGridEmpenho(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.Sequencia As " + DBGridEmpenho.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.Movimento As " + DBGridEmpenho.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.Documento As " + DBGridEmpenho.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.Quantidade As " + DBGridEmpenho.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.CCusto As " + DBGridEmpenho.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Nome As " + DBGridEmpenho.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " CafBensEmpenhoTmp.Observacao As " + DBGridEmpenho.Columns(6).DataField + "   " + Chr(13)
            SQL = SQL + " FROM CafBensEmpenhoTmp,CadCCusto"
            SQL = SQL + " WHERE CafBensEmpenhoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
            SQL = SQL + " AND  CafBensEmpenhoTmp.Sequencia = " + MSqlStr(TxtGridEmpenho(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 6
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridEmpenho(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridEmpenho(A): Mascara: TxtGridEmpenho(A) = MascRet
                        End If
                    Else
                        TxtGridEmpenho(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 4 Then
            SQL = "SELECT Nome FROM CadCCusto" + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + MSqlStr(TxtGridEmpenho(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
                TxtGridEmpenho(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridEmpenho(Index + 1) = TblCons("Nome")
                Set TblCons = Nothing
            End If
        End If
    End If
End Sub
Private Sub Calcular(MesBase As String)
    '****************************************************************************************************************************
    '  QUALQUER ALTERAÇÃO NESTA SUB - COMPARAR COM WINMERGE
    '             Private Sub Calcular do FrmCafBens
    '             Private Sub CmdOk do FrmCafCalculo
    '****************************************************************************************************************************
    Dim VrUfirMesAtual As Double
    Dim VrUfirMesAnterior As Double
    Dim VrUfirMesAtualDepr As Double
    Dim VrUfirMesAnteriorDepr As Double
    Dim VrMesAquisicao As Double
    Dim UfirMesAquisicao As Double
    Dim VrMesBaixa As Double
    Dim UfirMesBaixa As Double
    Dim VrMesBaixaDepr As Double
    Dim UfirMesBaixaDepr As Double
    Dim VrMesCorr As Double
    Dim VrMesDepr As Double
    Dim QtUfirMesDeprBens As Double
    Dim VrMesCDepr As Double
    Dim VrAtualBens As Double
    Dim QtUfirBaseBens As Double
    Dim VrCorrecaoBens As Double
    Dim VrDepreciacaoBens As Double
    Dim QtUfirDepreciacaoBens As Double
    Dim VrCorrecaoDeprBens As Double
    '****************************************************************************************************************************
    Dim Sinal As Double
    '****************************************************************************************************************************
    MesAnterior = Format(CDate(MDataPri(MesBase)) - 1, "MM/YYYY")
    MesAtual = Format(CDate(MDataPri(MesBase)), "MM/YYYY")
    ProximoMes = Format(CDate(MDataUlt(MesBase)) + 1, "MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAnterior)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAnterior, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAnterior = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAnteriorDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafUfir " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND MesAno  =  " + MSqlStr(MesAtual)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Screen.MousePointer = 0
        MsgBox "Não Cadastrado UFIR para o Mês :" + MesAtual, vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        Exit Sub
    Else
        MascTip = "9999999.99#,####": MascCpo = TblCons("Valor"): Mascara: VrUfirMesAtual = MascRet
        MascTip = "9999999.99#,####": MascCpo = TblCons("ValorDepreciacao"): Mascara: VrUfirMesAtualDepr = MascRet
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = " DELETE CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE MesAno = " + MSqlStr(MesAtual) + Chr(13)
    SQL = SQL + " AND   Empresa  =  " + MSqlStr(EmpresaBasica)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DataIni = MDataPri(MesAtual)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara: DataIniSql = MascRetSql
    MaxData = MDataUlt(MesAtual)
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFinSql = MascRetSql
    '****************************************************************************************************************************
    SQL = " UPDATE CafBens SET UfirBase = VrBase /VrUfirBase" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   DataBase <= " + DataFinSql + Chr(13)
    SQL = SQL + " AND  (DataBaixa >= " + DataIniSql + Chr(13)
    SQL = SQL + "       OR  DataBaixa IS NULL" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " AND Registro = " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            SQL = "SELECT * FROM CafUfir " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
            SQL = SQL + " AND MesAno  =  " + MSqlStr(Format(TblCons("DataBase"), "MM/YYYY"))
            Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
            If TblConsUfir.EOF Then
                Me.Hide
                Screen.MousePointer = 0
                MsgBox UCase("Não Cadastrado Ufir da Aquisição para a Empresa : " + EmpresaBasica + Chr(13) + Chr(13) + "       REGISTRO : " + TblCons("Registro") + "     Data Base : " + Format(TblCons("DataBase"), "MM/YYYY")), vbCritical, "Atenção  ! ! !"
                '****************************************************************************************************************************
                Arquivo.RollbackTrans
                '****************************************************************************************************************************
                Exit Sub
            End If
            VrUfirMesAno = TblConsUfir("Valor")
            VrUfirDeprMesAno = TblConsUfir("ValorDepreciacao")
            Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            Sinal = 1: If TblCons("VrBase") < 0 Then Sinal = -1
            '********************************************************************************************************************
            Registro = TblCons("Registro")                                                             ' REGISTRO
            Classe = TblCons("Classe")                                                                 ' CLASSE
            Empresa = TblCons("Empresa")                                                               ' EMPRESA
            DataBase = TblCons("DataBase")                                                             ' DataBase
            DataBaixa = TblCons("DataBaixa")                                                           ' DATABAIXA
            Taxa = TblCons("Taxa")                                                                     ' TAXA
             
            VrOriginalBens = TblCons("VrOriginal")                                                     ' VRORIGINALBENS
            VrBaseBens = TblCons("VrBase")                                                             ' VRBASEBENS
            QtUfirBaseBens = Round(VrBaseBens / TblCons("VrUfirBase"), 4)                              ' UFIRBASE
          
          
            
            VrUfirBaseBens = VrUfirMesAno                                                              ' VRUFIRBASE
            VrUfirBaseDeprBens = VrUfirDeprMesAno                                                      ' VRUFIRBASEDEPR
            
            
            
            QtUfirDepreciacaoBens = TblCons("UfirDepreciacao")
            
            If Sinal = 1 Then
                If Abs(QtUfirDepreciacaoBens) > Abs(QtUfirBaseBens) Then QtUfirDepreciacaoBens = QtUfirBaseBens ' UFIRDEPRECIACAO
            Else
                If QtUfirDepreciacaoBens < QtUfirBaseBens Then QtUfirDepreciacaoBens = QtUfirBaseBens ' UFIRDEPRECIACAO
            End If
            QtUfirAtual = QtUfirBaseBens - QtUfirDepreciacaoBens                                       ' UFIRATUAL
            
            VrCorrecaoBens = TblCons("VrCorrecao")                                                     ' VRCORRECAO
            VrDepreciacaoBens = TblCons("VrDepreciacao")                                               ' VRDEPRECIACAO
            VrCorrecaoDeprBens = TblCons("VrCorrecaoDepr")                                             ' VRCORRECAODEPR
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens         ' VRATUAL
            
            '********************************************************************************************************************
            VrAnteriorBase = TblCons("VrAtual")
            UfirAnteriorBase = TblCons("UfirAtual")
            
            VrAnteriorCorr = VrCorrecaoBens
            UfirAnteriorCorr = 0
            
            VrAnteriorDepr = VrDepreciacaoBens
            UfirAnteriorDepr = QtUfirDepreciacaoBens
            
            VrAnteriorCDepr = VrCorrecaoDeprBens
            UfirAnteriorCDepr = 0
            
            VrAtualBase = VrAnteriorBase
            UfirAtualBase = QtUfirAnteriorBase
            
            VrAtualCorr = VrAnteriorCorr
            UfirAtualCorr = QtUfirAnteriorCorr
            
            VrAtualDepr = VrAnteriorDepr
            UfirAtualDepr = QtUfirAnteriorDepr
            
            VrAtualCDepr = VrAnteriorCDepr
            UfirAtualCDepr = QtUfirAnteriorCDepr
            
            
            VrMesAquisicao = 0
            UfirMesAquisicao = 0
            
            VrMesBaixa = 0
            UfirMesBaixa = 0
            
            VrMesBaixaDepr = 0
            UfirMesBaixaDepr = 0
            
            VrMesCorr = 0
            UFIRMESCORR = 0
            
            VrMesDepr = 0
            UfirMesDepr = 0
            
            VrMesCDepr = 0
            UfirMesCdepr = 0
            
            VrAtualBase = 0
            UfirAtualBase = 0
            
            VrAtualCorr = 0
            UfirAtualCorr = 0
            
            VrAtualDepr = 0
            UfirAtualDepr = 0
            
            
            '********************************************************************************************************************
            'INSERINDO O SALDO DO Mes ATUAL
            '********************************************************************************************************************
            SQL = "INSERT INTO CafBensCalc (" + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Classe ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " MesAno ," + Chr(13)
            
            SQL = SQL + " VrAnteriorBase," + Chr(13)
            SQL = SQL + " UfirAnteriorBase," + Chr(13)
            
            SQL = SQL + " VrAnteriorCorr," + Chr(13)
            SQL = SQL + " UfirAnteriorCorr," + Chr(13)
            
            SQL = SQL + " VrAnteriorDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorDepr," + Chr(13)
            
            SQL = SQL + " VrAnteriorCDepr," + Chr(13)
            SQL = SQL + " UfirAnteriorCDepr," + Chr(13)
            
            SQL = SQL + " VrMesAquisicao," + Chr(13)
            SQL = SQL + " UfirMesAquisicao," + Chr(13)
            
            SQL = SQL + " VrMesBaixa," + Chr(13)
            SQL = SQL + " UfirMesBaixa," + Chr(13)
            
            SQL = SQL + " VrMesBaixaDepr," + Chr(13)
            SQL = SQL + " UfirMesBaixaDepr ," + Chr(13)
            
            SQL = SQL + " VrMesCorr," + Chr(13)
            SQL = SQL + " UfirMesCorr," + Chr(13)
            
            SQL = SQL + " VrMesDepr," + Chr(13)
            SQL = SQL + " UfirMesDepr," + Chr(13)
            
            SQL = SQL + " VrMesCDepr," + Chr(13)
            SQL = SQL + " UfirMesCDepr," + Chr(13)
            
            SQL = SQL + " VrAtualBase," + Chr(13)
            SQL = SQL + " UfirAtualBase," + Chr(13)
            
            SQL = SQL + " VrAtualCorr," + Chr(13)
            SQL = SQL + " UfirAtualCorr," + Chr(13)
            
            SQL = SQL + " VrAtualDepr," + Chr(13)
            SQL = SQL + " UfirAtualDepr," + Chr(13)
            
            SQL = SQL + " VrAtualCDepr," + Chr(13)
            SQL = SQL + " UfirAtualCDepr)" + Chr(13)
            
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                           'Registro
            SQL = SQL + MSqlDat("01/" + MesAtual) + ", " + Chr(13)                  'Data
            SQL = SQL + MSqlStr(Classe) + "," + Chr(13)                             'Classe
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)                            'Empresa
            SQL = SQL + MSqlStr(MesAtual) + "," + Chr(13)                           'MesAno
            
            SQL = SQL + MSqlNum(VrAnteriorBase) + "," + Chr(13)                     'VrAnteriorBase
            SQL = SQL + MSqlNum(UfirAnteriorBase) + "," + Chr(13)                   'UfirAnteriorBase
            
            SQL = SQL + MSqlNum(VrAnteriorCorr) + "," + Chr(13)                     'VrAnteriorCorr
            SQL = SQL + MSqlNum(UfirAnteriorCorr) + "," + Chr(13)                   'UfirAnteriorCorr
            
            SQL = SQL + MSqlNum(VrAnteriorDepr) + "," + Chr(13)                     'VrAnteriorDepr
            SQL = SQL + MSqlNum(UfirAnteriorDepr) + "," + Chr(13)                   'UfirAnteriorDepr
            
            SQL = SQL + MSqlNum(VrAnteriorCDepr) + "," + Chr(13)                    'VrAnteriorCDepr
            SQL = SQL + MSqlNum(UfirAnteriorCDepr) + "," + Chr(13)                  'UfirAnteriorCDepr
            
            SQL = SQL + MSqlNum(VrMesAquisicao) + "," + Chr(13)                     'VrMesAquisicao
            SQL = SQL + MSqlNum(UfirMesAquisicao) + "," + Chr(13)                   'UfirMesAquisicao
            
            SQL = SQL + MSqlNum(VrMesBaixa) + "," + Chr(13)                         'VrMesBaixa
            SQL = SQL + MSqlNum(UfirMesBaixa) + "," + Chr(13)                       'UfirMesBaixa
            
            SQL = SQL + MSqlNum(VrMesBaixaDepr) + "," + Chr(13)                     'VrMesBaixaDepr
            SQL = SQL + MSqlNum(UfirMesBaixaDepr) + "," + Chr(13)                   'UfirMesBaixaDepr
                        
            SQL = SQL + MSqlNum(VrMesCorr) + "," + Chr(13)                          'VrMesCorr
            SQL = SQL + MSqlNum(UFIRMESCORR) + "," + Chr(13)                        'UfirMesCorr
                        
            SQL = SQL + MSqlNum(VrMesDepr) + "," + Chr(13)                          'VrMesDepr
            SQL = SQL + MSqlNum(UfirMesDepr) + "," + Chr(13)                        'UfirMesDepr
            
            SQL = SQL + MSqlNum(VrMesCDepr) + "," + Chr(13)                         'VrMesCDepr
            SQL = SQL + MSqlNum(UfirMesCdepr) + "," + Chr(13)                       'UfirMesCDepr
                        
            SQL = SQL + MSqlNum(VrAnteriorBase) + "," + Chr(13)                     'VrAtualBase
            SQL = SQL + MSqlNum(UfirAnteriorBase) + "," + Chr(13)                   'UfirAtualBase
                        
            SQL = SQL + MSqlNum(VrAnteriorCorr) + "," + Chr(13)                     'VrAtualCorr
            SQL = SQL + MSqlNum(UfirAnteriorCorr) + "," + Chr(13)                   'UfirAtualCorr
            
            SQL = SQL + MSqlNum(VrAnteriorDepr) + "," + Chr(13)                     'VrAtualDepr
            SQL = SQL + MSqlNum(UfirAnteriorDepr) + "," + Chr(13)                   'UfirAtualDepr
            
            SQL = SQL + MSqlNum(VrAnteriorCDepr) + "," + Chr(13)                    'VrAtualCDepr
            SQL = SQL + MSqlNum(UfirAnteriorCDepr) + ") "                           'UfirAtualCDepr
            
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            'DIAS DE CALCULO
            '********************************************************************************************************************
            If Not (IsNull(DataBaixa)) Then
                DiasCalc = Val(Left(Format(CDate(DataBaixa), "DD/MM/YYYY"), 2))
            Else
                If CDate(DataBase) <= CDate("01/" + MesAtual) Then
                    DiasCalc = 30
                Else
                    DiasCalc = 30 - Val(Left(Format(CDate(DataBase), "DD/MM/YYYY"), 2))
                End If
            End If
            If DiasCalc < 1 Then DiasCalc = 0
            If DiasCalc > 30 Then DiasCalc = 30
            If DiasCalc >= 28 And Left(MesAtual, 2) = "03" Then DiasCalc = 30
            '********************************************************************************************************************
            'VR.CORREÇÃO
            '********************************************************************************************************************
            If VrUfirMesAtualDepr <> VrUfirMesAnterior Then
                VrMesCorr = Round((((QtUfirBaseBens * VrUfirMesAtualDepr) - (QtUfirBaseBens * VrUfirMesAnterior)) / 30 * DiasCalc), 2)
            Else
                VrMesCorr = 0
            End If
            VrCorrecaoBens = VrCorrecaoBens + VrMesCorr
            '********************************************************************************************************************
            'UFIR DEPRECIACAO
            '********************************************************************************************************************
            If Taxa <> 0 Then
                QtUfirMesDeprBens = Round((QtUfirBaseBens * Taxa / 100 / 12) / 30 * DiasCalc, 4)
                QtUfirDepreciacaoBensOk = QtUfirDepreciacaoBens
            Else
                QtUfirMesDeprBens = 0
                QtUfirDepreciacaoBensOk = 0
                
            End If
            QtUfirDepreciacaoBens = QtUfirDepreciacaoBens + QtUfirMesDeprBens
            '********************************************************************************************************************
            '100% DEPRECIACAO
            '********************************************************************************************************************
            If Sinal = 1 Then
                If QtUfirDepreciacaoBens > QtUfirBaseBens Then
                    QtUfirDepreciacaoBens = QtUfirBaseBens
                    QtUfirMesDeprBens = QtUfirDepreciacaoBens - QtUfirDepreciacaoBensOk
                    VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
                End If
            Else
                If QtUfirDepreciacaoBens < QtUfirBaseBens Then
                    QtUfirDepreciacaoBens = QtUfirBaseBens
                    QtUfirMesDeprBens = QtUfirDepreciacaoBens - QtUfirDepreciacaoBensOk
                    VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
                End If
            End If
            '********************************************************************************************************************
            'VR.DEPRECIACAO
            '********************************************************************************************************************
            VrMesDepr = Round(QtUfirMesDeprBens * VrUfirMesAtual, 2)
            VrDepreciacaoBens = VrDepreciacaoBens + VrMesDepr
            '********************************************************************************************************************
            'VR.CORREÇÃO DEPRECIACAO
            '********************************************************************************************************************
            If VrUfirMesAtual <> VrUfirMesAnteriorDepr Then
               VrMesCDepr = Round((((QtUfirDepreciacaoBens * VrUfirMesAtual) - (QtUfirDepreciacaoBens * VrUfirMesAnteriorDepr)) / 30 * DiasCalc), 2)
            Else
               VrMesCDepr = 0
            End If
            VrCorrecaoDeprBens = VrCorrecaoDeprBens + VrMesCDepr
            '********************************************************************************************************************
            'SALDO
            '********************************************************************************************************************
            If Sinal = 1 Then
                If VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens < 0 Then
                   VrDepreciacaoBens = VrDepreciacaoBens - (VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens)
                End If
            Else
                If VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens > 0 Then
                   VrDepreciacaoBens = VrDepreciacaoBens - (VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens)
                End If
            End If
            '********************************************************************************************************************
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens
            '********************************************************************************************************************
            QtUfirBaseBens = QtUfirBaseBens - QtUfirDepreciacaoBens
            '********************************************************************************************************************
            'AJUSTE DA CORREÇÃO DA DEPRECIAÇÃO BASEANDO NA DIFERENÇA
            '********************************************************************************************************************
            VrBensPelaUfir = Round(QtUfirBaseBens * VrUfirMesAtual, 2)
            '********************************************************************************************************************
            VrDifPelaUfir = VrAtualBens - VrBensPelaUfir
            '********************************************************************************************************************
            VrDepreciacaoBens = VrDepreciacaoBens + VrDifPelaUfir
            '********************************************************************************************************************
            VrAtualBens = VrBaseBens + VrCorrecaoBens - VrDepreciacaoBens - VrCorrecaoDeprBens
            '********************************************************************************************************************
            'AQUISIÇÃO NO Mes
            '********************************************************************************************************************
            VrMesAquisicao = 0: UfirMesAquisicao = 0
            If Format(CDate(DataBase), "MM/YYYY") = Format(TblWorkEmp("Data"), "MM/YYYY") Then
                VrMesAquisicao = VrBaseBens
                UfirMesAquisicao = QtUfirBaseBens
            End If
            '********************************************************************************************************************
            'BAIXA NO Mes
            '********************************************************************************************************************
            VrMesBaixa = 0: UfirMesBaixa = 0
            VrMesBaixaDepr = 0: UfirMesBaixaDepr = 0
            If Not (IsNull(DataBaixa)) Then
                If Format(CDate(DataBaixa), "MM/YYYY") = Format(TblWorkEmp("Data"), "MM/YYYY") Then
                    VrMesBaixa = VrBaseBens
                    UfirMesBaixa = QtUfirBaseBens
                    VrMesBaixaDepr = VrDepreciacaoBens + VrCorrecaoDeprBens
                    UfirMesBaixaDepr = QtUfirMesDeprBens
                End If
            End If
            '********************************************************************************************************************
            'AJUSTANDO
            '********************************************************************************************************************
            SQL = "UPDATE CafBensCalc SET " + Chr(13)
            
            SQL = SQL + " VrMesAquisicao = " + MSqlNum(VrMesAquisicao) + ", " + Chr(13)                                         'VrMesAquisicao
            SQL = SQL + " UfirMesAquisicao = " + MSqlNum(UfirMesAquisicao) + ", " + Chr(13)                                     'UfirMesAquisicao
            
            SQL = SQL + " VrMesBaixa = " + MSqlNum(VrMesBaixa) + ", " + Chr(13)                                                 'VrMesBaixa
            SQL = SQL + " UfirMesBaixa = " + MSqlNum(UfirMesBaixa) + ", " + Chr(13)                                             'UfirMesBaixa
            
            SQL = SQL + " VrMesBaixaDepr = " + MSqlNum(VrMesBaixaDepr) + ", " + Chr(13)                                         'VrMesBaixaDepr
            SQL = SQL + " UfirMesBaixaDepr = " + MSqlNum(UfirMesBaixaDepr) + ", " + Chr(13)                                     'UfirMesBaixa
            
            SQL = SQL + " VrMesCorr = " + MSqlNum(VrMesCorr) + ", " + Chr(13)                                                   'VrMesCorr
            SQL = SQL + " UfirMesCorr = " + MSqlNum(VrMesCorr / VrUfirBaseBens) + ", " + Chr(13)                                'UfirMesCorr
            
            SQL = SQL + " VrMesDepr = " + MSqlNum(VrMesDepr) + ", " + Chr(13)                                                   'VrMesDepr
            SQL = SQL + " UfirMesDepr = " + MSqlNum(VrMesDepr / VrUfirBaseDeprBens) + ", " + Chr(13)                            'UfirMesDepr
            
            SQL = SQL + " VrMesCDepr = " + MSqlNum(VrMesCDepr) + ", " + Chr(13)                                                 'VrMesCDepr
            SQL = SQL + " UfirMesCDepr = " + MSqlNum(VrMesCDepr / VrUfirBaseDeprBens) + ", " + Chr(13)                          'UfirMesCDepr
              
            SQL = SQL + " VrAtualBase = " + MSqlNum(VrAtualBens) + ", " + Chr(13)                                               'VrAtualBase
            SQL = SQL + " UfirAtualBase = " + MSqlNum(QtUfirBaseBens) + ", " + Chr(13)                                          'UfirAtual
            
            SQL = SQL + " VrAtualCorr = " + MSqlNum(VrAnteriorCorr + VrCorrecaoBens) + ", " + Chr(13)                           'VrAtualCorr
            SQL = SQL + " UfirAtualCorr = " + MSqlNum((VrAnteriorCorr + VrCorrecaoBens) / VrUfirBaseBens) + ", " + Chr(13)      'UfirAtualCorr
            
            SQL = SQL + " VrAtualDepr = " + MSqlNum(VrAnteriorDepr + VrMesDepr) + ", " + Chr(13)                                'VrAtualDepr
            SQL = SQL + " UfirAtualDepr = " + MSqlNum((VrAnteriorDepr + VrMesDepr) / VrUfirBaseDeprBens) + ", " + Chr(13)       'UfirAtualDepr
            
            SQL = SQL + " VrAtualCDepr = " + MSqlNum(VrAnteriorCDepr + VrMesCDepr) + ", " + Chr(13)                             'VrAtualDepr
            SQL = SQL + " UfirAtualCDepr = " + MSqlNum((VrAnteriorCDepr + VrMesCDepr) / VrUfirBaseDeprBens) + "  " + Chr(13)    'UfirAtualDepr
            
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesAtual)
            SQL = SQL + " AND   Registro =  " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            'AJUSTANDO
            '********************************************************************************************************************
            SQL = "UPDATE CafBens SET " + Chr(13)
            SQL = SQL + " UfirDepreciacao = " + MSqlNum(QtUfirDepreciacaoBens) + "," + Chr(13)
            SQL = SQL + " UfirAtual = " + MSqlNum(QtUfirBaseBens) + ", " + Chr(13)
            SQL = SQL + " VrUfirBaseDepr = " + MSqlNum(VrUfirBaseDeprBens) + ", " + Chr(13)
            SQL = SQL + " VrCorrecao = " + MSqlStr(MStr(MVal(VrCorrecaoBens))) + ", " + Chr(13)                                 'VrCorrecao
            SQL = SQL + " VrDepreciacao = " + MSqlStr(MStr(MVal(VrDepreciacaoBens))) + ", " + Chr(13)                           'VrDepreciacao
            SQL = SQL + " VrCorrecaoDepr = " + MSqlStr(MStr(MVal(VrCorrecaoDeprBens))) + ", " + Chr(13)                         'VrMesCDepr
            SQL = SQL + " VrAtual = " + MSqlStr(MStr(MVal(VrAtualBens))) + ", " + Chr(13)                                       'VrAtual
            SQL = SQL + " DataCalculo = " + MSqlDat(MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))) + " " + Chr(13)               'DataCalculo
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
            SQL = SQL + " AND Registro =  " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Arquivo.CommitTrans
End Sub
Private Sub ImportarGems()
    Desativa_Botao
    Me.Hide
    Ms = ""
    Ms = Ms + "Deseja Importar os Bens da Gems" + Chr(13) + Chr(13)
    Ms = Ms + "compras de " + MDataPri(TblWorkEmp("Data")) + " a " + MDataUlt(TblWorkEmp("Data")) + Chr(13) + Chr(13)
    Ms = Ms + "Cfops : " + "1551,2551,3551,1406,2406,3406"
    Msg = MsgBox(Ms + " ???", vbQuestion + vbYesNo, "Atenção !!!")
    Me.Show: DoEvents
    If Msg = vbYes Then
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        Titulo = Me.Caption
        Me.Caption = "Selecionando Ufir...": DoEvents
        '****************************************************************************************************************************
        SQL = "SELECT * FROM CafUfir " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno  =  " + MSqlStr(Format(TblWorkEmp("Data"), "MM/YYYY"))
        Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
        If TblConsUfir.EOF Then
            Me.Hide
            Screen.MousePointer = 0
            MsgBox UCase("Não Cadastrado Ufir da Aquisição para a " + Chr(13) + Chr(13) + "Empresa : " + TblWorkEmp("Empresa") + "     Data Base : " + Format(TblWorkEmp("Data"), "MM/YYYY")), vbCritical, "Atenção  ! ! !"
            Exit Sub
        End If
        VrUfirMesAno = TblConsUfir("Valor")
        VrUfirDeprMesAno = TblConsUfir("ValorDepreciacao")
        Set TblConsUfir = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        Me.Caption = "Selecionando Registros...": DoEvents
        '****************************************************************************************************************************
        SQL = " SELECT G.Registro," + Chr(13)
        SQL = SQL + " C.ClasseContabil AS Classe," + Chr(13)
        SQL = SQL + " G.DocumentoEmitente AS Fornecedor," + Chr(13)
        SQL = SQL + " F.Razao AS FornecedorNome," + Chr(13)
        SQL = SQL + " G.Documento," + Chr(13)
        SQL = SQL + " G.DocumentoEspecie," + Chr(13)
        SQL = SQL + " G.DocumentoSerie," + Chr(13)
        SQL = SQL + " G.ChaveNfe," + Chr(13)
        SQL = SQL + " C.Ciap," + Chr(13)
        SQL = SQL + " C.Produto||' '||C.DescricaoCaf AS Descricao," + Chr(13)
        SQL = SQL + " G.Data," + Chr(13)
        SQL = SQL + " I.Quantidade," + Chr(13)
        SQL = SQL + " I.Embalagem," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.Sequencia," + Chr(13)
        SQL = SQL + " C.CreditoIcms," + Chr(13)
        SQL = SQL + " C.CreditoIcmsSt," + Chr(13)
        SQL = SQL + " C.CreditoIcmsCt," + Chr(13)
        SQL = SQL + " C.CreditoIcmsDa," + Chr(13)
        SQL = SQL + " C.IcmsDifal" + Chr(13)
        SQL = SQL + " FROM   EstGems G,EstGemsItem I,EstGemsCaf C,CadFornecedor F" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.Registro = C.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = C.Produto" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   G.Cfop IN ('1551', '2551', '3551', '1406', '2406', '3406')" + Chr(13)
       'SQL = SQL + " AND   G.Registro ='0200000000173517'"     'TESTE
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsGems.EOF) Then
            TblConsGems.MoveFirst
            While Not (TblConsGems.EOF)
                Classe = TblConsGems("Classe")
                Fornecedor = TblConsGems("Fornecedor")
                Produto = Left(TblConsGems("Descricao"), 7)
                Documento = TblConsGems("Documento")
                DocumentoEspecie = TblConsGems("DocumentoEspecie")
                DocumentoSerie = TblConsGems("DocumentoSerie")
                Data = TblConsGems("Data")
                Sequencia = MVal(TblConsGems("Sequencia"))
                '********************************************************************************************************************
                CodLocal = "00"
                CCusto = "000" + Empresa
                Grupo = "0001-01"
                FornecedorNome = TblConsGems("FornecedorNome")
                ChaveNfe = TblConsGems("ChaveNfe")
                BaixaChaveNfe = ""
                Classificacao = ""
                Area = ""
                BaixaMotivo = ""
                Contabil = ""
                Ciap = TblConsGems("Ciap")
                EmFormacao = ""
                ConferidoOk = ""
                Descricao = TblConsGems("Descricao")
                Observacao = "GERADO BASE GEMS : " + TblConsGems("Registro")
                Aquisicao = Data
                DataBase = Data
                DataBaixa = ""
                Taxa = 0
                Fator = TblConsGems("Quantidade") * TblConsGems("Embalagem")
                VrOriginal = TblConsGems("Total")
                VrBase = TblConsGems("Total")
                VrUfirBase = TblConsGems("Total") / VrUfirMesAno
                VrUfirBaseDepr = 0
                UfirBase = VrUfirMesAno
                VrCorrecao = 0
                VrDepreciacao = 0
                UfirDepreciacao = VrUfirDeprMesAno
                VrCorrecaodepr = 0
                VrAtual = TblConsGems("Total")
                UfirAtual = VrUfirMesAno
                CreditoIcms = TblConsGems("CreditoIcms")
                CreditoIcmsSt = TblConsGems("CreditoIcmsSt")
                CreditoIcmsCt = TblConsGems("CreditoIcmsCt")
                CreditoIcmsDa = TblConsGems("CreditoIcmsDa")
                IcmsDifal = TblConsGems("IcmsDifal")
                CiapInicial = ""
                CiapFinal = ""
                CiapEscrituracao = ""
                Vinculo = Registro
                DataCalculo = ""
                '********************************************************************************************************************
                SQL = "SELECT Registro FROM CafBens " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classe = " + MSqlStr(Classe) + Chr(13)
                SQL = SQL + " AND   Fornecedor = " + MSqlStr(Fornecedor) + Chr(13)
                SQL = SQL + " AND   Produto = " + MSqlStr(Produto) + Chr(13)
                SQL = SQL + " AND   Documento = " + MSqlStr(Documento) + Chr(13)
                SQL = SQL + " AND   Especie = " + MSqlStr(DocumentoEspecie) + Chr(13)
                SQL = SQL + " AND   Serie = " + MSqlStr(DocumentoSerie) + Chr(13)
                SQL = SQL + " AND   Aquisicao = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Empresa = TblWorkEmp("Empresa")
                    '********************************************************************************************************************
                    SQL = "SELECT MAX(Registro) AS Registro FROM CafBens " + Chr(13)
                    SQL = SQL + " WHERE Classe = " + MSqlStr(Classe)
                    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
                    If MNull(TblConsReg("Registro")) <> "" Then
                       Registro = Classe + MFormat(MVal(Mid(TblConsReg("Registro"), 3, 5)) + 1, "#####") + "-00"
                    Else
                       Registro = Classe + MFormat(1, "#####") + "-00"
                    End If
                    Set TblConsReg = Nothing
                    '********************************************************************************************************************
                    Me.Caption = "Incluindo ..." + Registro + " " + TblConsGems("Descricao"): DoEvents
                    '********************************************************************************************************************
                    If Descricao = Produto Then
                       SQL = "SELECT NomeComplementar FROM CadProduto " + Chr(13)
                       SQL = SQL + " WHERE Cpdigo = " + MSqlStr(Produto) + Chr(13)
                       Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                       If Not (TblConsPro.EOF) Then
                          Descricao = Produto + " " + TblConsPro("NomeComplementar")
                       End If
                       Set TblConsPro = Nothing
                    End If
                    '********************************************************************************************************************
                    SQL = " INSERT INTO CafBens (" + Chr(13)
                    SQL = SQL + " Registro," + Chr(13)
                    SQL = SQL + " Empresa," + Chr(13)
                    SQL = SQL + " Classe," + Chr(13)
                    SQL = SQL + " Local," + Chr(13)
                    SQL = SQL + " Ccusto," + Chr(13)
                    SQL = SQL + " Grupo," + Chr(13)
                    SQL = SQL + " Fornecedor," + Chr(13)
                    SQL = SQL + " FornecedorNome," + Chr(13)
                    SQL = SQL + " ItemNf," + Chr(13)
                    SQL = SQL + " Documento," + Chr(13)
                    SQL = SQL + " Especie," + Chr(13)
                    SQL = SQL + " Serie," + Chr(13)
                    SQL = SQL + " ChaveNfe," + Chr(13)
                    SQL = SQL + " BaixaChaveNfe," + Chr(13)
                    SQL = SQL + " Classificacao," + Chr(13)
                    SQL = SQL + " Area," + Chr(13)
                    SQL = SQL + " BaixaMotivo," + Chr(13)
                    SQL = SQL + " Contabil," + Chr(13)
                    SQL = SQL + " Ciap," + Chr(13)
                    SQL = SQL + " EmFormacao," + Chr(13)
                    SQL = SQL + " ConferidoOk," + Chr(13)
                    SQL = SQL + " Descricao," + Chr(13)
                    SQL = SQL + " Observacao," + Chr(13)
                    SQL = SQL + " Aquisicao," + Chr(13)
                    SQL = SQL + " DataBase," + Chr(13)
                    SQL = SQL + " DataBaixa," + Chr(13)
                    SQL = SQL + " Taxa," + Chr(13)
                    SQL = SQL + " Fator," + Chr(13)
                    SQL = SQL + " VrOriginal," + Chr(13)
                    SQL = SQL + " VrBase," + Chr(13)
                    SQL = SQL + " VrUfirBase," + Chr(13)
                    SQL = SQL + " VrUfirBaseDepr," + Chr(13)
                    SQL = SQL + " UfirBase," + Chr(13)
                    SQL = SQL + " VrCorrecao," + Chr(13)
                    SQL = SQL + " VrDepreciacao," + Chr(13)
                    SQL = SQL + " UfirDepreciacao," + Chr(13)
                    SQL = SQL + " VrCorrecaodepr," + Chr(13)
                    SQL = SQL + " VrAtual," + Chr(13)
                    SQL = SQL + " UfirAtual," + Chr(13)
                    SQL = SQL + " CreditoIcms," + Chr(13)
                    SQL = SQL + " CreditoIcmsSt," + Chr(13)
                    SQL = SQL + " CreditoIcmsCt," + Chr(13)
                    SQL = SQL + " CreditoIcmsDa," + Chr(13)
                    SQL = SQL + " IcmsDifal," + Chr(13)
                    SQL = SQL + " CiapInicial," + Chr(13)
                    SQL = SQL + " CiapFinal," + Chr(13)
                    SQL = SQL + " CiapEscrituracao," + Chr(13)
                    SQL = SQL + " Produto," + Chr(13)
                    SQL = SQL + " Vinculo," + Chr(13)
                    SQL = SQL + " DataCalculo)" + Chr(13)
                    SQL = SQL + " VALUES(" + Chr(13)
                    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                    'Registro
                    SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)                                     'Empresa
                    SQL = SQL + MSqlStr(Classe) + "," + Chr(13)                                      'Classe
                    SQL = SQL + MSqlStr(CodLocal) + "," + Chr(13)                                    'Local
                    SQL = SQL + MSqlStr(CCusto) + "," + Chr(13)                                      'Ccusto
                    SQL = SQL + MSqlStr(Grupo) + "," + Chr(13)                                       'Grupo
                    SQL = SQL + MSqlStr(Fornecedor) + "," + Chr(13)                                  'Fornecedor
                    SQL = SQL + MSqlStr(FornecedorNome) + "," + Chr(13)                              'FornecedorNome
                    SQL = SQL + MSqlNum(Sequencia) + "," + Chr(13)                                   'ItemNf
                    SQL = SQL + MSqlStr(Documento) + "," + Chr(13)                                   'Documento
                    SQL = SQL + MSqlStr(DocumentoEspecie) + "," + Chr(13)                            'Especie
                    SQL = SQL + MSqlStr(DocumentoSerie) + "," + Chr(13)                              'Serie
                    SQL = SQL + MSqlStr(ChaveNfe) + "," + Chr(13)                                    'ChaveNfe
                    SQL = SQL + MSqlStr(BaixaChaveNfe) + "," + Chr(13)                               'BaixaChaveNfe
                    SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)                               'Classificacao
                    SQL = SQL + MSqlStr(Area) + "," + Chr(13)                                        'Area
                    SQL = SQL + MSqlStr(BaixaMotivo) + "," + Chr(13)                                 'BaixaMotivo
                    SQL = SQL + MSqlStr(Contabil) + "," + Chr(13)                                    'Contabil
                    SQL = SQL + MSqlStr(Ciap) + "," + Chr(13)                                        'Ciap
                    SQL = SQL + MSqlStr(EmFormacao) + "," + Chr(13)                                  'EmFormacao
                    SQL = SQL + MSqlStr(ConferidoOk) + "," + Chr(13)                                 'ConferidoOk
                    SQL = SQL + MSqlStr(Descricao) + "," + Chr(13)                                   'Descricao
                    SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)                                  'Observacao
                    SQL = SQL + MSqlDat(Aquisicao) + "," + Chr(13)                                   'Aquisicao
                    SQL = SQL + MSqlDat(DataBase) + "," + Chr(13)                                    'DataBase
                    SQL = SQL + MSqlDat(DataBaixa) + "," + Chr(13)                                   'DataBaixa
                    SQL = SQL + MSqlNum(Taxa) + "," + Chr(13)                                        'Taxa
                    SQL = SQL + MSqlNum(Fator) + "," + Chr(13)                                       'Fator
                    SQL = SQL + MSqlNum(VrOriginal) + "," + Chr(13)                                  'VrOriginal
                    SQL = SQL + MSqlNum(VrBase) + "," + Chr(13)                                      'VrBase
                    SQL = SQL + MSqlNum(VrUfirBase) + "," + Chr(13)                                  'VrUfirBase
                    SQL = SQL + MSqlNum(VrUfirBaseDepr) + "," + Chr(13)                              'VrUfirBaseDepr
                    SQL = SQL + MSqlNum(UfirBase) + "," + Chr(13)                                    'UfirBase
                    SQL = SQL + MSqlNum(VrCorrecao) + "," + Chr(13)                                  'VrCorrecao
                    SQL = SQL + MSqlNum(VrDepreciacao) + "," + Chr(13)                               'VrDepreciacao
                    SQL = SQL + MSqlNum(UfirDepreciacao) + "," + Chr(13)                             'UfirDepreciacao
                    SQL = SQL + MSqlNum(VrCorrecaodepr) + "," + Chr(13)                              'VrCorrecaodepr
                    SQL = SQL + MSqlNum(VrAtual) + "," + Chr(13)                                     'VrAtual
                    SQL = SQL + MSqlNum(UfirAtual) + "," + Chr(13)                                   'UfirAtual
                    SQL = SQL + MSqlNum(CreditoIcms) + "," + Chr(13)                                 'CreditoIcms
                    SQL = SQL + MSqlNum(CreditoIcmsSt) + "," + Chr(13)                               'CreditoIcmsSt
                    SQL = SQL + MSqlNum(CreditoIcmsCt) + "," + Chr(13)                               'CreditoIcmsCt
                    SQL = SQL + MSqlNum(CreditoIcmsDa) + "," + Chr(13)                               'CreditoIcmsDa
                    SQL = SQL + MSqlNum(IcmsDifal) + "," + Chr(13)                                   'IcmsDifal
                    SQL = SQL + MSqlStr(CiapInicial) + "," + Chr(13)                                 'CiapInicial
                    SQL = SQL + MSqlStr(CiapFinal) + "," + Chr(13)                                   'CiapFinal
                    SQL = SQL + MSqlStr(CiapEscrituracao) + "," + Chr(13)                            'CiapEscrituracao
                    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                                     'Produto
                    SQL = SQL + MSqlStr(Vinculo) + "," + Chr(13)                                     'Vinculo
                    SQL = SQL + MSqlDat(DataCalculo) + ")"                                           'DataCalculo
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " UPDATE CafBens SET" + Chr(13)
                    SQL = SQL + " CreditoIcms = " + MSqlNum(CreditoIcms) + "," + Chr(13)                                'CreditoIcms
                    SQL = SQL + " CreditoIcmsSt = " + MSqlNum(CreditoIcmsSt) + "," + Chr(13)                            'CreditoIcmsSt
                    SQL = SQL + " CreditoIcmsCt = " + MSqlNum(CreditoIcmsCt) + "," + Chr(13)                            'CreditoIcmsCt
                    SQL = SQL + " CreditoIcmsDa = " + MSqlNum(CreditoIcmsDa) + "," + Chr(13)                            'CreditoIcmsDa
                    SQL = SQL + " IcmsDifal = " + MSqlNum(IcmsDifal) + "," + Chr(13)                                    'IcmsDifal
                    SQL = SQL + " CiapInicial = " + MSqlStr(CiapInicial) + "," + Chr(13)                                'CiapInicial
                    SQL = SQL + " CiapFinal = " + MSqlStr(CiapFinal) + "," + Chr(13)                                    'CiapFinal
                    SQL = SQL + " CiapEscrituracao = " + MSqlStr(CiapEscrituracao) + " " + Chr(13)                      'CiapEscrituracao
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro"))
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblConsGems.MoveNext
            Wend
        End If
        Set TblConsGems = Nothing
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    Ativa_Botao
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub
