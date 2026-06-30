VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivSpedPisCofins1100 
   Caption         =   "Cadastro do Registro 1100/1500-Controle de Crédito Fiscais"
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
   Icon            =   "FrmLivSpedPisCofins1100.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.TextBox TxtDataBaseCredito 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5775
         MaxLength       =   10
         TabIndex        =   9
         Top             =   480
         Width           =   1200
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   3500
         Left            =   270
         TabIndex        =   17
         Top             =   1250
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   6165
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "PIS"
         TabPicture(0)   =   "FrmLivSpedPisCofins1100.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "COFINS"
         TabPicture(1)   =   "FrmLivSpedPisCofins1100.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame2"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame2 
            Height          =   2950
            Left            =   -74800
            TabIndex        =   45
            Top             =   420
            Width           =   10515
            Begin VB.TextBox TxtVlCredApu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   47
               ToolTipText     =   "Valor do Crédito apurado na Escrituração Fiscal Digital ou em demonstrativo DACON de períodos anteriores."
               Top             =   360
               Width           =   1920
            End
            Begin VB.TextBox TxtVlCredExtApu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   49
               ToolTipText     =   "Valor de Crédito Extemporâneo Apurado (Registro 1501),referente a Período Anterior"
               Top             =   720
               Width           =   1920
            End
            Begin VB.TextBox TxtVltotcredapu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   51
               ToolTipText     =   "Valor Total do Crédito Apurado "
               Top             =   1080
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDescPaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   53
               ToolTipText     =   "Valor do Crédito utilizado mediante Desconto, em Período(s) Anterior(es)"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredperpaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   55
               ToolTipText     =   "Valor do Crédito utilizado mediante Pedido de Ressarcimento, em Período(s) Anterior(es)"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDCOmppaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   57
               ToolTipText     =   "Valor do Crédito utilizado mediante Declaração de Compensação Intermediária (Crédito de Exportação), em Período(s) Anterior(es)"
               Top             =   2160
               Width           =   1920
            End
            Begin VB.TextBox TxtSdCredDispEfd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   59
               ToolTipText     =   "Saldo do Crédito Disponível para Utilização neste Período de Escrituração "
               Top             =   2550
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDescEfd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   61
               ToolTipText     =   "Valor do Crédito descontado neste período de escrituração"
               Top             =   720
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredpeRefD 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   63
               ToolTipText     =   "Valor do Crédito objeto de Pedido de Ressarcimento (PER) neste período de escrituração"
               Top             =   1080
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDCOmpefd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   65
               ToolTipText     =   "Valor do Crédito utilizado mediante Declaração"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredtrans 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   67
               ToolTipText     =   "Valor do crédito transferido em evento de cisão, fusão ou incorporação"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredout 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   69
               ToolTipText     =   "Valor do crédito utilizado por outras formas"
               Top             =   2160
               Width           =   1920
            End
            Begin VB.TextBox TxtSlDCRedFim 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   1
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   71
               ToolTipText     =   "Saldo de créditos a utilizar em período de apuração futuro"
               Top             =   2550
               Width           =   1920
            End
            Begin VB.Label LblVlcredapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Apu Cofins:"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   46
               Top             =   360
               Width           =   1440
            End
            Begin VB.Label LblVlcredextapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Ext.Apu :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   48
               Top             =   720
               Width           =   1245
            End
            Begin VB.Label LblVltotcredapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Tot.Cred.Apu :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   50
               Top             =   1080
               Width           =   1245
            End
            Begin VB.Label LblVlcredDescPaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Desc.Pa.Ant :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   52
               Top             =   1440
               Width           =   1575
            End
            Begin VB.Label LblVlcredperpaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Per.Pa.Ant :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   54
               Top             =   1800
               Width           =   1440
            End
            Begin VB.Label LblVlcredDCOmppaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Dcomp.Pa.Ant :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   56
               Top             =   2160
               Width           =   1695
            End
            Begin VB.Label LblSDCReddispefd 
               AutoSize        =   -1  'True
               Caption         =   "&Sd.Cred.Disp.Efd :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   58
               Top             =   2550
               Width           =   1320
            End
            Begin VB.Label LblVlcredDescEfd 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Desc.Efd :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   60
               Top             =   720
               Width           =   1335
            End
            Begin VB.Label LblVlcredpeRefD 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Per.Efd :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   62
               Top             =   1080
               Width           =   1200
            End
            Begin VB.Label LblVlcredDCOmpefd 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Dcomp.Efd :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   64
               Top             =   1440
               Width           =   1455
            End
            Begin VB.Label LblVlcredtrans 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Trans :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   66
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label LblVlcredout 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Out :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   68
               Top             =   2160
               Width           =   930
            End
            Begin VB.Label LblSlDCRedFim 
               AutoSize        =   -1  'True
               Caption         =   "&Sld.Cred.Fim :"
               Height          =   210
               Index           =   1
               Left            =   5085
               TabIndex        =   70
               Top             =   2550
               Width           =   990
            End
         End
         Begin VB.Frame Frame1 
            Height          =   2950
            Left            =   200
            TabIndex        =   18
            Top             =   420
            Width           =   10515
            Begin VB.TextBox TxtSlDCRedFim 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   44
               ToolTipText     =   "Saldo de créditos a utilizar em período de apuração futuro"
               Top             =   2550
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredout 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   42
               ToolTipText     =   "Valor do crédito utilizado por outras formas"
               Top             =   2160
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredtrans 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   40
               ToolTipText     =   "Valor do crédito transferido em evento de cisão, fusão ou incorporação"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDCOmpefd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   38
               ToolTipText     =   "Valor do Crédito utilizado mediante Declaração"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredpeRefD 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   36
               ToolTipText     =   "Valor do Crédito objeto de Pedido de Ressarcimento (PER) neste período de escrituração"
               Top             =   1080
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDescEfd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   7080
               MaxLength       =   16
               TabIndex        =   34
               ToolTipText     =   "Valor do Crédito descontado neste período de escrituração"
               Top             =   720
               Width           =   1920
            End
            Begin VB.TextBox TxtSdCredDispEfd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   32
               ToolTipText     =   "Saldo do Crédito Disponível para Utilização neste Período de Escrituração "
               Top             =   2550
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDCOmppaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   30
               ToolTipText     =   "Valor do Crédito utilizado mediante Declaração de Compensação Intermediária (Crédito de Exportação), em Período(s) Anterior(es)"
               Top             =   2160
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredperpaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   28
               ToolTipText     =   "Valor do Crédito utilizado mediante Pedido de Ressarcimento, em Período(s) Anterior(es)"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtVlcredDescPaant 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   26
               ToolTipText     =   "Valor do Crédito utilizado mediante Desconto, em Período(s) Anterior(es)"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox TxtVltotcredapu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   24
               ToolTipText     =   "Valor Total do Crédito Apurado "
               Top             =   1080
               Width           =   1920
            End
            Begin VB.TextBox TxtVlCredExtApu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   22
               ToolTipText     =   "Valor de Crédito Extemporâneo Apurado (Registro 1501),referente a Período Anterior"
               Top             =   720
               Width           =   1920
            End
            Begin VB.TextBox TxtVlCredApu 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   2685
               MaxLength       =   16
               TabIndex        =   20
               ToolTipText     =   "Valor do Crédito apurado na Escrituração Fiscal Digital ou em demonstrativo DACON de períodos anteriores."
               Top             =   360
               Width           =   1920
            End
            Begin VB.Label LblSlDCRedFim 
               AutoSize        =   -1  'True
               Caption         =   "&Sld.Cred.Fim :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   43
               Top             =   2550
               Width           =   990
            End
            Begin VB.Label LblVlcredout 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Out :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   41
               Top             =   2160
               Width           =   930
            End
            Begin VB.Label LblVlcredtrans 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Trans :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   39
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label LblVlcredDCOmpefd 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Dcomp.Efd :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   37
               Top             =   1440
               Width           =   1455
            End
            Begin VB.Label LblVlcredpeRefD 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Per.Efd :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   35
               Top             =   1080
               Width           =   1200
            End
            Begin VB.Label LblVlcredDescEfd 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Desc.Efd :"
               Height          =   210
               Index           =   0
               Left            =   5085
               TabIndex        =   33
               Top             =   720
               Width           =   1335
            End
            Begin VB.Label LblSDCReddispefd 
               AutoSize        =   -1  'True
               Caption         =   "&Sd.Cred.Disp.Efd :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   31
               Top             =   2550
               Width           =   1320
            End
            Begin VB.Label LblVlcredDCOmppaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Dcomp.Pa.Ant :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   29
               Top             =   2160
               Width           =   1695
            End
            Begin VB.Label LblVlcredperpaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Per.Pa.Ant :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   27
               Top             =   1800
               Width           =   1440
            End
            Begin VB.Label LblVlcredDescPaant 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Desc.Pa.Ant :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   25
               Top             =   1440
               Width           =   1575
            End
            Begin VB.Label LblVltotcredapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Tot.Cred.Apu :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   23
               Top             =   1080
               Width           =   1245
            End
            Begin VB.Label LblVlcredextapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Ext.Apu :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   21
               Top             =   720
               Width           =   1245
            End
            Begin VB.Label LblVlcredapu 
               AutoSize        =   -1  'True
               Caption         =   "&Vl.Cred.Apu Pis :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   19
               Top             =   360
               Width           =   1230
            End
         End
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   10
         TabIndex        =   2
         Top             =   150
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4900
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   4
         Top             =   150
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   10
         TabIndex        =   7
         Top             =   480
         Width           =   1200
      End
      Begin VB.TextBox TxtOrigCred 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8205
         MaxLength       =   2
         TabIndex        =   11
         ToolTipText     =   "01-Operação Própria 02-Crédito Transferido"
         Top             =   480
         Width           =   420
      End
      Begin VB.TextBox TxtCnpjSuc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9540
         MaxLength       =   14
         TabIndex        =   13
         Top             =   480
         Width           =   1680
      End
      Begin VB.TextBox TxtCodCred 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   3
         TabIndex        =   15
         Top             =   820
         Width           =   580
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   72
         Top             =   5100
         Width           =   10515
         _Version        =   65536
         _ExtentX        =   18547
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   73
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1100.frx":0342
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   74
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1100.frx":0A94
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   75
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
         TabIndex        =   76
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1100.frx":11E6
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   77
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1100.frx":1938
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   78
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofins1100.frx":208A
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   79
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   80
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   690
         Top             =   5520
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
         Left            =   150
         Top             =   5400
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":2624
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":2940
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":2C5C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":2F78
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":3854
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":3B70
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":3FC4
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":4418
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1100.frx":4734
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   83
         ToolTipText     =   "Efetivar"
         Top             =   5100
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofins1100.frx":4A4E
      End
      Begin VB.Label LblDataBaseCredito 
         AutoSize        =   -1  'True
         Caption         =   "&Data Base do Crédito :"
         Height          =   210
         Left            =   4020
         TabIndex        =   8
         Top             =   480
         Width           =   1620
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   4000
         TabIndex        =   3
         Top             =   180
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5340
         TabIndex        =   5
         Top             =   150
         Width           =   5895
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   150
         TabIndex        =   6
         Top             =   480
         Width           =   420
      End
      Begin VB.Label LblOrigcred 
         AutoSize        =   -1  'True
         Caption         =   "&Orig.Cred :"
         Height          =   210
         Left            =   7290
         TabIndex        =   10
         Top             =   480
         Width           =   780
      End
      Begin VB.Label LblCnpjsUc 
         AutoSize        =   -1  'True
         Caption         =   "&Cnpj Suc :"
         Height          =   210
         Left            =   8760
         TabIndex        =   12
         Top             =   480
         Width           =   735
      End
      Begin VB.Label LblCoDCRed 
         AutoSize        =   -1  'True
         Caption         =   "&Cod.Cred :"
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   820
         Width           =   765
      End
      Begin VB.Label LblCoDCRedDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2490
         TabIndex        =   16
         Top             =   820
         Width           =   5895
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
         TabIndex        =   82
         Top             =   4800
         Width           =   11100
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   81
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
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
      Begin VB.CheckBox ChkConsolidado 
         Caption         =   "&Consolidado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   345
         Left            =   4350
         TabIndex        =   84
         Top             =   0
         Width           =   1500
      End
   End
End
Attribute VB_Name = "FrmLivSpedPisCofins1100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofins1100 As Recordset
Dim TblLivSpedPisCofins1100Aux As Recordset
Dim Registro As String
Dim EmpConsolidado As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    EmpConsolidado = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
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
'********************************************************************************************************************************
Private Sub ChkConsolidado_Click()
    '****************************************************************************************************************************
    Limpa_Campos
    Ativa_Botao
    '****************************************************************************************************************************
    If ChkConsolidado.Value = 1 Then
       EmpConsolidado = "00"
    Else
       EmpConsolidado = TblWorkEmp("Empresa")
    End If
End Sub
'********************************************************************************************************************************
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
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
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtDataBaseCredito.Enabled = True
    TxtOrigCred.Enabled = True
    TxtCnpjSuc.Enabled = True
    TxtCodCred.Enabled = True
    '*******************************************************************************************************
    TxtVlCredApu(0).Enabled = True
    TxtVlCredExtApu(0).Enabled = True
    TxtVltotcredapu(0).Enabled = True
    TxtVlcredDescPaant(0).Enabled = True
    TxtVlcredperpaant(0).Enabled = True
    TxtVlcredDCOmppaant(0).Enabled = True
    TxtSdCredDispEfd(0).Enabled = True
    TxtVlcredDescEfd(0).Enabled = True
    TxtVlcredpeRefD(0).Enabled = True
    TxtVlcredDCOmpefd(0).Enabled = True
    TxtVlcredtrans(0).Enabled = True
    TxtVlcredout(0).Enabled = True
    TxtSlDCRedFim(0).Enabled = True
    
    TxtVlCredApu(1).Enabled = True
    TxtVlCredExtApu(1).Enabled = True
    TxtVltotcredapu(1).Enabled = True
    TxtVlcredDescPaant(1).Enabled = True
    TxtVlcredperpaant(1).Enabled = True
    TxtVlcredDCOmppaant(1).Enabled = True
    TxtSdCredDispEfd(1).Enabled = True
    TxtVlcredDescEfd(1).Enabled = True
    TxtVlcredpeRefD(1).Enabled = True
    TxtVlcredDCOmpefd(1).Enabled = True
    TxtVlcredtrans(1).Enabled = True
    TxtVlcredout(1).Enabled = True
    TxtSlDCRedFim(1).Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtDataBaseCredito.Enabled = False
    TxtOrigCred.Enabled = False
    TxtCnpjSuc.Enabled = False
    TxtCodCred.Enabled = False
    
    TxtVlCredApu(0).Enabled = False
    TxtVlCredExtApu(0).Enabled = False
    TxtVltotcredapu(0).Enabled = False
    TxtVlcredDescPaant(0).Enabled = False
    TxtVlcredperpaant(0).Enabled = False
    TxtVlcredDCOmppaant(0).Enabled = False
    TxtSdCredDispEfd(0).Enabled = False
    TxtVlcredDescEfd(0).Enabled = False
    TxtVlcredpeRefD(0).Enabled = False
    TxtVlcredDCOmpefd(0).Enabled = False
    TxtVlcredtrans(0).Enabled = False
    TxtVlcredout(0).Enabled = False
    TxtSlDCRedFim(0).Enabled = False
    
    TxtVlCredApu(1).Enabled = False
    TxtVlCredExtApu(1).Enabled = False
    TxtVltotcredapu(1).Enabled = False
    TxtVlcredDescPaant(1).Enabled = False
    TxtVlcredperpaant(1).Enabled = False
    TxtVlcredDCOmppaant(1).Enabled = False
    TxtSdCredDispEfd(1).Enabled = False
    TxtVlcredDescEfd(1).Enabled = False
    TxtVlcredpeRefD(1).Enabled = False
    TxtVlcredDCOmpefd(1).Enabled = False
    TxtVlcredtrans(1).Enabled = False
    TxtVlcredout(1).Enabled = False
    TxtSlDCRedFim(1).Enabled = False
    
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofins1100.EOF Or TblLivSpedPisCofins1100.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofins1100 WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1100("Registro"))
    Set TblLivSpedPisCofins1100Aux = AbreTabela.SqlSELECT(SQL)
    SQL = "SELECT * FROM LivSpedPisCofins1500 WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1100("Registro"))
    Set TblLivSpedPisCofins1500Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofins1100Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofins1100Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofins1100Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofins1100Aux("DataBaseCredito"))) Then TxtDataBaseCredito = Trim(TblLivSpedPisCofins1100Aux("DataBaseCredito")) Else TxtDataBaseCredito = ""
    If Not (IsNull(TblLivSpedPisCofins1100Aux("OrigCred"))) Then TxtOrigCred = MFormat(TblLivSpedPisCofins1100Aux("OrigCred"), "##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("CnpjSuc"))) Then TxtCnpjSuc = Trim(TblLivSpedPisCofins1100Aux("CnpjSuc")) Else TxtCnpjSuc = ""
    If Not (IsNull(TblLivSpedPisCofins1100Aux("CodCred"))) Then TxtCodCred = Trim(TblLivSpedPisCofins1100Aux("CodCred")) Else TxtCodCred = ""
    
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlCredApu"))) Then TxtVlCredApu(0) = MFormat(TblLivSpedPisCofins1100Aux("VlCredApu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlCredExtApu"))) Then TxtVlCredExtApu(0) = MFormat(TblLivSpedPisCofins1100Aux("VlCredExtApu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Vltotcredapu"))) Then TxtVltotcredapu(0) = MFormat(TblLivSpedPisCofins1100Aux("Vltotcredapu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlcredDescPaant"))) Then TxtVlcredDescPaant(0) = MFormat(TblLivSpedPisCofins1100Aux("VlcredDescPaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Vlcredperpaant"))) Then TxtVlcredperpaant(0) = MFormat(TblLivSpedPisCofins1100Aux("Vlcredperpaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlcredDCOmppaant"))) Then TxtVlcredDCOmppaant(0) = MFormat(TblLivSpedPisCofins1100Aux("VlcredDCOmppaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("SDCReddispefd"))) Then TxtSdCredDispEfd(0) = MFormat(TblLivSpedPisCofins1100Aux("SDCReddispefd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlcredDescEfd"))) Then TxtVlcredDescEfd(0) = MFormat(TblLivSpedPisCofins1100Aux("VlcredDescEfd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlcredpeRefD"))) Then TxtVlcredpeRefD(0) = MFormat(TblLivSpedPisCofins1100Aux("VlcredpeRefD"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("VlcredDCOmpefd"))) Then TxtVlcredDCOmpefd(0) = MFormat(TblLivSpedPisCofins1100Aux("VlcredDCOmpefd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Vlcredtrans"))) Then TxtVlcredtrans(0) = MFormat(TblLivSpedPisCofins1100Aux("Vlcredtrans"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("Vlcredout"))) Then TxtVlcredout(0) = MFormat(TblLivSpedPisCofins1100Aux("Vlcredout"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1100Aux("SlDCRedFim"))) Then TxtSlDCRedFim(0) = MFormat(TblLivSpedPisCofins1100Aux("SlDCRedFim"), "999999999999#,##")
    
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlCredApu"))) Then TxtVlCredApu(1) = MFormat(TblLivSpedPisCofins1500Aux("VlCredApu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlCredExtApu"))) Then TxtVlCredExtApu(1) = MFormat(TblLivSpedPisCofins1500Aux("VlCredExtApu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("Vltotcredapu"))) Then TxtVltotcredapu(1) = MFormat(TblLivSpedPisCofins1500Aux("Vltotcredapu"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlcredDescPaant"))) Then TxtVlcredDescPaant(1) = MFormat(TblLivSpedPisCofins1500Aux("VlcredDescPaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("Vlcredperpaant"))) Then TxtVlcredperpaant(1) = MFormat(TblLivSpedPisCofins1500Aux("Vlcredperpaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlcredDCOmppaant"))) Then TxtVlcredDCOmppaant(1) = MFormat(TblLivSpedPisCofins1500Aux("VlcredDCOmppaant"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("SDCReddispefd"))) Then TxtSdCredDispEfd(1) = MFormat(TblLivSpedPisCofins1500Aux("SDCReddispefd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlcredDescEfd"))) Then TxtVlcredDescEfd(1) = MFormat(TblLivSpedPisCofins1500Aux("VlcredDescEfd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlcredpeRefD"))) Then TxtVlcredpeRefD(1) = MFormat(TblLivSpedPisCofins1500Aux("VlcredpeRefD"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("VlcredDCOmpefd"))) Then TxtVlcredDCOmpefd(1) = MFormat(TblLivSpedPisCofins1500Aux("VlcredDCOmpefd"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("Vlcredtrans"))) Then TxtVlcredtrans(1) = MFormat(TblLivSpedPisCofins1500Aux("Vlcredtrans"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("Vlcredout"))) Then TxtVlcredout(1) = MFormat(TblLivSpedPisCofins1500Aux("Vlcredout"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1500Aux("SlDCRedFim"))) Then TxtSlDCRedFim(1) = MFormat(TblLivSpedPisCofins1500Aux("SlDCRedFim"), "999999999999#,##")
    DescricaoEmpresa
    DescricaoCodCred
    Registro = TxtRegistro
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '--------------------------------------- INDEX 0 -----------------------------------------------------------
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseCredito": CpoTxt(NCpo) = TxtDataBaseCredito: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "OrigCred": CpoTxt(NCpo) = TxtOrigCred: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjSuc": CpoTxt(NCpo) = TxtCnpjSuc: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodCred": CpoTxt(NCpo) = TxtCodCred: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlCredApu": CpoTxt(NCpo) = TxtVlCredApu(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlCredExtApu": CpoTxt(NCpo) = TxtVlCredExtApu(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vltotcredapu": CpoTxt(NCpo) = TxtVltotcredapu(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDescPaant": CpoTxt(NCpo) = TxtVlcredDescPaant(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredperpaant": CpoTxt(NCpo) = TxtVlcredperpaant(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDCOmppaant": CpoTxt(NCpo) = TxtVlcredDCOmppaant(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SDCReddispefd": CpoTxt(NCpo) = TxtSdCredDispEfd(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDescEfd": CpoTxt(NCpo) = TxtVlcredDescEfd(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredpeRefD": CpoTxt(NCpo) = TxtVlcredpeRefD(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDCOmpefd": CpoTxt(NCpo) = TxtVlcredDCOmpefd(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredtrans": CpoTxt(NCpo) = TxtVlcredtrans(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredout": CpoTxt(NCpo) = TxtVlcredout(0): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SlDCRedFim": CpoTxt(NCpo) = TxtSlDCRedFim(0): CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofins1100 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo Index1
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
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
        GoTo Index1
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivSpedPisCofins1100 SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
Index1:
    '--------------------------------------- INDEX 1 -----------------------------------------------------------
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseCredito": CpoTxt(NCpo) = TxtDataBaseCredito: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "OrigCred": CpoTxt(NCpo) = TxtOrigCred: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjSuc": CpoTxt(NCpo) = TxtCnpjSuc: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodCred": CpoTxt(NCpo) = TxtCodCred: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlCredApu": CpoTxt(NCpo) = TxtVlCredApu(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlCredExtApu": CpoTxt(NCpo) = TxtVlCredExtApu(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vltotcredapu": CpoTxt(NCpo) = TxtVltotcredapu(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDescPaant": CpoTxt(NCpo) = TxtVlcredDescPaant(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredperpaant": CpoTxt(NCpo) = TxtVlcredperpaant(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDCOmppaant": CpoTxt(NCpo) = TxtVlcredDCOmppaant(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SDCReddispefd": CpoTxt(NCpo) = TxtSdCredDispEfd(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDescEfd": CpoTxt(NCpo) = TxtVlcredDescEfd(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredpeRefD": CpoTxt(NCpo) = TxtVlcredpeRefD(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlcredDCOmpefd": CpoTxt(NCpo) = TxtVlcredDCOmpefd(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredtrans": CpoTxt(NCpo) = TxtVlcredtrans(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlcredout": CpoTxt(NCpo) = TxtVlcredout(1): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SlDCRedFim": CpoTxt(NCpo) = TxtSlDCRedFim(1): CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofins1500 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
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
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivSpedPisCofins1500 SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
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
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    If TxtRegistro = "" Then Exit Sub
    TabNavegacao.Tab = 0
    FocoPoint = False
    
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtDataBaseCredito = ""
    TxtOrigCred = ""
    TxtCnpjSuc = ""
    TxtCodCred = ""
    
    TxtVlCredApu(0) = ""
    TxtVlCredExtApu(0) = ""
    TxtVltotcredapu(0) = ""
    TxtVlcredDescPaant(0) = ""
    TxtVlcredperpaant(0) = ""
    TxtVlcredDCOmppaant(0) = ""
    TxtSdCredDispEfd(0) = ""
    TxtVlcredDescEfd(0) = ""
    TxtVlcredpeRefD(0) = ""
    TxtVlcredDCOmpefd(0) = ""
    TxtVlcredtrans(0) = ""
    TxtVlcredout(0) = ""
    TxtSlDCRedFim(0) = ""
    
    TxtVlCredApu(1) = ""
    TxtVlCredExtApu(1) = ""
    TxtVltotcredapu(1) = ""
    TxtVlcredDescPaant(1) = ""
    TxtVlcredperpaant(1) = ""
    TxtVlcredDCOmppaant(1) = ""
    TxtSdCredDispEfd(1) = ""
    TxtVlcredDescEfd(1) = ""
    TxtVlcredpeRefD(1) = ""
    TxtVlcredDCOmpefd(1) = ""
    TxtVlcredtrans(1) = ""
    TxtVlcredout(1) = ""
    TxtSlDCRedFim(1) = ""
    
    LblEmpresaDescricao.Caption = ""
    LblCodCredDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
        'If TxtDataBaseCredito  = "" Then TxtDataBaseCredito.SetFocus : Exit Sub
        'If TxtOrigCred  = "" Then TxtOrigCred.SetFocus : Exit Sub
        'If TxtCnpjSuc  = "" Then TxtCnpjSuc.SetFocus : Exit Sub
        'If TxtCodCred  = "" Then TxtCodCred.SetFocus : Exit Sub
        'If TxtVlCredApu  = "" Then TxtVlCredApu.SetFocus : Exit Sub
        'If TxtVlCredExtApu  = "" Then TxtVlCredExtApu.SetFocus : Exit Sub
        'If TxtVltotcredapu  = "" Then TxtVltotcredapu.SetFocus : Exit Sub
        'If TxtVlcredDescPaant  = "" Then TxtVlcredDescPaant.SetFocus : Exit Sub
        'If TxtVlcredperpaant  = "" Then TxtVlcredperpaant.SetFocus : Exit Sub
        'If TxtVlcredDCOmppaant  = "" Then TxtVlcredDCOmppaant.SetFocus : Exit Sub
        'If TxtSdCredDispEfd  = "" Then TxtSdCredDispEfd.SetFocus : Exit Sub
        'If TxtVlcredDescEfd  = "" Then TxtVlcredDescEfd.SetFocus : Exit Sub
        'If TxtVlcredpeRefD  = "" Then TxtVlcredpeRefD.SetFocus : Exit Sub
        'If TxtVlcredDCOmpefd  = "" Then TxtVlcredDCOmpefd.SetFocus : Exit Sub
        'If TxtVlcredtrans  = "" Then TxtVlcredtrans.SetFocus : Exit Sub
        'If TxtVlcredout  = "" Then TxtVlcredout.SetFocus : Exit Sub
        'If TxtSlDCRedFim  = "" Then TxtSlDCRedFim.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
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
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofins1100.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: GoTo 849
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofins1100"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        '***********************************************************************************************************
849
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofins1500.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofins1100"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofins1100.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadLivSpedPisCofins1100 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofins1100.EOF) Then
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
    '****************************************************************************************************************************
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '****************************************************************************************************************************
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
    On Error Resume Next
    TblLivSpedPisCofins1100.MoveFirst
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
    If TblLivSpedPisCofins1100.BOF Then Exit Sub
    TblLivSpedPisCofins1100.MovePrevious
    If TblLivSpedPisCofins1100.BOF Then Exit Sub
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
    If TblLivSpedPisCofins1100.EOF Then Exit Sub
    TblLivSpedPisCofins1100.MoveNext
    If TblLivSpedPisCofins1100.EOF Then Exit Sub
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
    TblLivSpedPisCofins1100.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofins1100.AbsolutePosition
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
    On Error Resume Next
    TblLivSpedPisCofins1100.MoveFirst
    TblLivSpedPisCofins1100.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofins1100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofins1100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofins1100.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivSpedPisCofins1100"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofins1100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofins1100.MoveFirst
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
            SQL = "SELECT MAX(Registro) FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(EmpConsolidado)
            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
            Set TblConsReg = Nothing
            TxtRegistro = EmpConsolidado + Mid(TxtRegistro, 3)
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtRegistro
        FrmGridLivSpedPisCofins1100.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    TxtRegistro = MFormat(TxtRegistro, "##########")
    If TxtEmpresa = "" Then TxtEmpresa = EmpConsolidado: DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    If TxtDataBaseCredito = "" Then TxtDataBaseCredito = Format(MDataUlt(MDataAnt(TxtData)), "DD/MM/YYYY")
    TxtRegistro = EmpConsolidado + Mid(TxtRegistro, 3)
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofins1100 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofins1100.EOF) Then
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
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
        FGrid = True
        Set Foco = Me.TxtEmpresa
        FrmGridEmpresa.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        TxtEmpresa = MFormat(TxtEmpresa, "##")
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    If TxtEmpresa = "00" Then
       LblEmpresaDescricao.Caption = "CONSOLIDADO"
       ChkConsolidado.Value = 1
       Exit Sub
    End If
    
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
        ChkConsolidado.Value = 0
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
    If TxtRegistro <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        TxtData = MFormat(TxtData, "##/##/####")
    End If
End Sub
Private Sub TxtDataBaseCredito_GotFocus()
    If TxtRegistro <> "" And (TxtDataBaseCredito = "" Or Val(TxtDataBaseCredito) = 0) Then
        If TxtDataBaseCredito = "" Then TxtDataBaseCredito = Format(MDataUlt(MDataAnt(TxtData)), "DD/MM/YYYY")
    End If
    TxtDataBaseCredito.SelStart = 0
    TxtDataBaseCredito.SelLength = Len(TxtDataBaseCredito)
    TxtDataBaseCredito.BackColor = &H80000016
End Sub
Private Sub TxtDataBaseCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataBaseCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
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
Private Sub TxtDataBaseCredito_LostFocus()
    TxtDataBaseCredito.BackColor = &H80000005
    If Len(TxtDataBaseCredito) <> 0 Then
        Set Foco = Me.TxtDataBaseCredito
        DataPri = MDataPri(TxtData)
        TxtDataBaseCredito = MFormat(TxtDataBaseCredito, "##/##/####")
        If CDate(TxtDataBaseCredito) >= CDate(DataPri) Then
            Me.Hide
            MsgBox "Confirme se Data é Superior a " + DataPri, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
        End If
    End If
End Sub
Private Sub TxtOrigCred_GotFocus()
    TxtOrigCred.SelStart = 0
    TxtOrigCred.SelLength = Len(TxtOrigCred)
    TxtOrigCred.BackColor = &H80000016
End Sub
Private Sub TxtOrigCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOrigCred_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOrigCred_LostFocus()
    TxtOrigCred.BackColor = &H80000005
    If Len(TxtOrigCred) <> 0 Then
        TxtOrigCred = MFormat(TxtOrigCred, "##")
        If Not (TxtOrigCred = "01" Or TxtOrigCred = "02") Then TxtOrigCred.SetFocus
    End If
End Sub
Private Sub TxtCnpjSuc_GotFocus()
    TxtCnpjSuc.SelStart = 0
    TxtCnpjSuc.SelLength = Len(TxtCnpjSuc)
    TxtCnpjSuc.BackColor = &H80000016
End Sub
Private Sub TxtCnpjSuc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjSuc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjSuc_LostFocus()
    TxtCnpjSuc.BackColor = &H80000005
    If MVal(TxtCnpjSuc) <> 0 Then
        TxtCnpjSuc = MFormat(TxtCnpjSuc, "##############")
        GetCgcCpf = Mid(TxtCnpjSuc, 1, 2) + "." + Mid(TxtCnpjSuc, 3, 3) + "." + Mid(TxtCnpjSuc, 6, 3) + "/" + Mid(TxtCnpjSuc, 9, 4) + "-" + Mid(TxtCnpjSuc, 13, 2)
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjSuc.SetFocus
            Exit Sub
        End If
    Else
        TxtCnpjSuc = ""
    End If
End Sub
Private Sub TxtCodCred_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodCred.SelStart = 0
    TxtCodCred.SelLength = Len(TxtCodCred)
    TxtCodCred.BackColor = &H80000016
End Sub
Private Sub TxtCodCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodCred = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodCred
        FrmGridLivSpedPisCofinsTipCred.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 0: TxtVlCredApu(0).SetFocus
End Sub
Private Sub TxtCodCred_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = 0: TxtVlCredApu(0).SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodCred_LostFocus()
    TxtCodCred.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodCred) <> 0 Then
        TxtCodCred = MFormat(TxtCodCred, "###")
        DescricaoCodCred
    End If
End Sub
Private Sub DescricaoCodCred()
    If TxtCodCred = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivSpedPisCofinsTipCred WHERE Codigo = " + MSqlStr(TxtCodCred)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodCredDescricao.Caption = TblCons("Nome")
    Else
        LblCodCredDescricao.Caption = ""
        If TxtCodCred <> "" Then
            MsgBox "CodCred Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodCred = ""
            TxtCodCred.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlCredApu_GotFocus(Index As Integer)
    If MVal(TxtVlCredApu(Index)) = 0 Then
       If Index = 0 Then
            TxtVlCredApu(0) = "0,00"
            TxtVlCredExtApu(0) = "0,00"
            TxtVltotcredapu(0) = "0,00"
            TxtVlcredDescPaant(0) = "0,00"
            TxtVlcredperpaant(0) = "0,00"
            TxtVlcredDCOmppaant(0) = "0,00"
            TxtSdCredDispEfd(0) = "0,00"
            TxtVlcredDescEfd(0) = "0,00"
            TxtVlcredpeRefD(0) = "0,00"
            TxtVlcredDCOmpefd(0) = "0,00"
            TxtVlcredtrans(0) = "0,00"
            TxtVlcredout(0) = "0,00"
            TxtSlDCRedFim(0) = "0,00"
            SQL = "SELECT SlDCRedFim FROM LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MDataAnt(TxtData)), MDataUlt(MDataAnt(TxtData))) + Chr(13)
            Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofins1100.EOF) Then
             TxtVlCredApu(Index) = MFormat(TblLivSpedPisCofins1100("SlDCRedFim"), "999999999999#,##"): Ajustar (Index)
            End If
            Set TblLivSpedPisCofins1100 = Nothing
       Else
            TxtVlCredApu(1) = "0,00"
            TxtVlCredExtApu(1) = "0,00"
            TxtVltotcredapu(1) = "0,00"
            TxtVlcredDescPaant(1) = "0,00"
            TxtVlcredperpaant(1) = "0,00"
            TxtVlcredDCOmppaant(1) = "0,00"
            TxtSdCredDispEfd(1) = "0,00"
            TxtVlcredDescEfd(1) = "0,00"
            TxtVlcredpeRefD(1) = "0,00"
            TxtVlcredDCOmpefd(1) = "0,00"
            TxtVlcredtrans(1) = "0,00"
            TxtVlcredout(1) = "0,00"
            TxtSlDCRedFim(1) = "0,00"
            SQL = "SELECT SlDCRedFim FROM LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MDataAnt(TxtData)), MDataUlt(MDataAnt(TxtData))) + Chr(13)
            Set TblLivSpedPisCofins1500 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofins1500.EOF) Then
               TxtVlCredApu(Index) = MFormat(TblLivSpedPisCofins1500("SlDCRedFim"), "999999999999#,##"): Ajustar (Index)
            End If
            Set TblLivSpedPisCofins1500 = Nothing
       End If
    End If
    TxtVlCredApu(Index).SelStart = 0
    TxtVlCredApu(Index).SelLength = Len(TxtVlCredApu(Index))
    TxtVlCredApu(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlCredApu_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlCredApu_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlCredApu_LostFocus(Index As Integer)
    TxtVlCredApu(Index).BackColor = &H80000005
    If Len(TxtVlCredApu(Index)) <> 0 Then
        TxtVlCredApu(Index) = MFormat(TxtVlCredApu(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlCredExtApu_GotFocus(Index As Integer)
    TxtVlCredExtApu(Index).SelStart = 0
    TxtVlCredExtApu(Index).SelLength = Len(TxtVlCredExtApu(Index))
    TxtVlCredExtApu(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlCredExtApu_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlCredExtApu_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlCredExtApu_LostFocus(Index As Integer)
    TxtVlCredExtApu(Index).BackColor = &H80000005
    If Len(TxtVlCredExtApu(Index)) <> 0 Then
        TxtVlCredExtApu(Index) = MFormat(TxtVlCredExtApu(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVltotcredapu_GotFocus(Index As Integer)
    TxtVltotcredapu(Index).SelStart = 0
    TxtVltotcredapu(Index).SelLength = Len(TxtVltotcredapu(Index))
    TxtVltotcredapu(Index).BackColor = &H80000016
End Sub
Private Sub TxtVltotcredapu_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVltotcredapu_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVltotcredapu_LostFocus(Index As Integer)
    TxtVltotcredapu(Index).BackColor = &H80000005
    If Len(TxtVltotcredapu(Index)) <> 0 Then
        TxtVltotcredapu(Index) = MFormat(TxtVltotcredapu(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredDescPaant_GotFocus(Index As Integer)
    TxtVlcredDescPaant(Index).SelStart = 0
    TxtVlcredDescPaant(Index).SelLength = Len(TxtVlcredDescPaant(Index))
    TxtVlcredDescPaant(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredDescPaant_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredDescPaant_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredDescPaant_LostFocus(Index As Integer)
    TxtVlcredDescPaant(Index).BackColor = &H80000005
    If Len(TxtVlcredDescPaant(Index)) <> 0 Then
        TxtVlcredDescPaant(Index) = MFormat(TxtVlcredDescPaant(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredperpaant_GotFocus(Index As Integer)
    TxtVlcredperpaant(Index).SelStart = 0
    TxtVlcredperpaant(Index).SelLength = Len(TxtVlcredperpaant(Index))
    TxtVlcredperpaant(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredperpaant_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredperpaant_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredperpaant_LostFocus(Index As Integer)
    TxtVlcredperpaant(Index).BackColor = &H80000005
    If Len(TxtVlcredperpaant(Index)) <> 0 Then
        TxtVlcredperpaant(Index) = MFormat(TxtVlcredperpaant(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredDCOmppaant_GotFocus(Index As Integer)
    TxtVlcredDCOmppaant(Index).SelStart = 0
    TxtVlcredDCOmppaant(Index).SelLength = Len(TxtVlcredDCOmppaant(Index))
    TxtVlcredDCOmppaant(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredDCOmppaant_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredDCOmppaant_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredDCOmppaant_LostFocus(Index As Integer)
    TxtVlcredDCOmppaant(Index).BackColor = &H80000005
    If Len(TxtVlcredDCOmppaant(Index)) <> 0 Then
        TxtVlcredDCOmppaant(Index) = MFormat(TxtVlcredDCOmppaant(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtSdCredDispEfd_GotFocus(Index As Integer)
    TxtSdCredDispEfd(Index).SelStart = 0
    TxtSdCredDispEfd(Index).SelLength = Len(TxtSdCredDispEfd(Index))
    TxtSdCredDispEfd(Index).BackColor = &H80000016
End Sub
Private Sub TxtSdCredDispEfd_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSdCredDispEfd_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdCredDispEfd_LostFocus(Index As Integer)
    TxtSdCredDispEfd(Index).BackColor = &H80000005
    If Len(TxtSdCredDispEfd(Index)) <> 0 Then
        TxtSdCredDispEfd(Index) = MFormat(TxtSdCredDispEfd(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredDescEfd_GotFocus(Index As Integer)
    TxtVlcredDescEfd(Index).SelStart = 0
    TxtVlcredDescEfd(Index).SelLength = Len(TxtVlcredDescEfd(Index))
    TxtVlcredDescEfd(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredDescEfd_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredDescEfd_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredDescEfd_LostFocus(Index As Integer)
    TxtVlcredDescEfd(Index).BackColor = &H80000005
    If Len(TxtVlcredDescEfd(Index)) <> 0 Then
        TxtVlcredDescEfd(Index) = MFormat(TxtVlcredDescEfd(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredpeRefD_GotFocus(Index As Integer)
    TxtVlcredpeRefD(Index).SelStart = 0
    TxtVlcredpeRefD(Index).SelLength = Len(TxtVlcredpeRefD(Index))
    TxtVlcredpeRefD(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredpeRefD_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredpeRefD_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredpeRefD_LostFocus(Index As Integer)
    TxtVlcredpeRefD(Index).BackColor = &H80000005
    If Len(TxtVlcredpeRefD(Index)) <> 0 Then
        TxtVlcredpeRefD(Index) = MFormat(TxtVlcredpeRefD(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredDCOmpefd_GotFocus(Index As Integer)
    TxtVlcredDCOmpefd(Index).SelStart = 0
    TxtVlcredDCOmpefd(Index).SelLength = Len(TxtVlcredDCOmpefd(Index))
    TxtVlcredDCOmpefd(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredDCOmpefd_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredDCOmpefd_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredDCOmpefd_LostFocus(Index As Integer)
    TxtVlcredDCOmpefd(Index).BackColor = &H80000005
    If Len(TxtVlcredDCOmpefd(Index)) <> 0 Then
        TxtVlcredDCOmpefd(Index) = MFormat(TxtVlcredDCOmpefd(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredtrans_GotFocus(Index As Integer)
    TxtVlcredtrans(Index).SelStart = 0
    TxtVlcredtrans(Index).SelLength = Len(TxtVlcredtrans(Index))
    TxtVlcredtrans(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredtrans_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredtrans_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredtrans_LostFocus(Index As Integer)
    TxtVlcredtrans(Index).BackColor = &H80000005
    If Len(TxtVlcredtrans(Index)) <> 0 Then
        TxtVlcredtrans(Index) = MFormat(TxtVlcredtrans(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtVlcredout_GotFocus(Index As Integer)
    TxtVlcredout(Index).SelStart = 0
    TxtVlcredout(Index).SelLength = Len(TxtVlcredout(Index))
    TxtVlcredout(Index).BackColor = &H80000016
End Sub
Private Sub TxtVlcredout_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlcredout_KeyPress(Index As Integer, KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlcredout_LostFocus(Index As Integer)
    TxtVlcredout(Index).BackColor = &H80000005
    If Len(TxtVlcredout(Index)) <> 0 Then
        TxtVlcredout(Index) = MFormat(TxtVlcredout(Index), "999999999999#,##"): Ajustar (Index)
    End If
End Sub
Private Sub TxtSlDCRedFim_GotFocus(Index As Integer)
    TxtSlDCRedFim(Index).SelStart = 0
    TxtSlDCRedFim(Index).SelLength = Len(TxtSlDCRedFim(Index))
    TxtSlDCRedFim(Index).BackColor = &H80000016
End Sub
Private Sub TxtSlDCRedFim_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSlDCRedFim_KeyPress(Index As Integer, KeyAscii As Integer)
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
        If Index = 0 Then
            TabNavegacao.Tab = 1: TxtVlCredApu(1).SetFocus
        Else
            Botao_Gravar
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSlDCRedFim_LostFocus(Index As Integer)
    TxtSlDCRedFim(Index).BackColor = &H80000005
    If Len(TxtSlDCRedFim(Index)) <> 0 Then
        TxtSlDCRedFim(Index) = MFormat(TxtSlDCRedFim(Index), "999999999999#,##"): Ajustar (Index)
     End If
End Sub
Private Sub Ajustar(Index As Integer)
    '---------------------------------------------------------------------------------------------------------------------------------------
    Vltotcredapu = MVal(TxtVlCredApu(Index)) + MVal(TxtVlCredExtApu(Index))
    TxtVltotcredapu(Index) = MFormat(Vltotcredapu, "999999999999#,##")
    '---------------------------------------------------------------------------------------------------------------------------------------
    SdCredDispEfd = MVal(TxtVltotcredapu(Index)) - MVal(TxtVlcredDescPaant(Index)) - MVal(TxtVlcredperpaant(Index)) - MVal(TxtVlcredDCOmppaant(Index))
    TxtSdCredDispEfd(Index) = MFormat(SdCredDispEfd, "999999999999#,##")
    '---------------------------------------------------------------------------------------------------------------------------------------
    SldCredFim = TxtSdCredDispEfd(Index) - (MVal(TxtVlcredDescEfd(Index)) - MVal(TxtVlcredpeRefD(Index)) - MVal(TxtVlcredDCOmpefd(Index)) - MVal(TxtVlcredtrans(Index)) - MVal(TxtVlcredout(Index)))
    TxtSlDCRedFim(Index) = MFormat(SldCredFim, "999999999999#,##")
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
