VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivSpedPisCofinsF130 
   Caption         =   "Cadastro do Registro F130-Aquisição/Contribuição"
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
   Icon            =   "FrmLivSpedPisCofinsF130.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4245
         Left            =   30
         TabIndex        =   1
         Top             =   150
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7488
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmLivSpedPisCofinsF130.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "SSFrame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Pis e Cofins"
         TabPicture(1)   =   "FrmLivSpedPisCofinsF130.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSFrame2"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Dados Auxiliares"
         TabPicture(2)   =   "FrmLivSpedPisCofinsF130.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "SSFrame3"
         Tab(2).ControlCount=   1
         Begin Threed.SSFrame SSFrame1 
            Height          =   3500
            Left            =   150
            TabIndex        =   2
            Top             =   450
            Width           =   10900
            _Version        =   65536
            _ExtentX        =   19226
            _ExtentY        =   6174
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
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1980
               MaxLength       =   10
               TabIndex        =   4
               Tag             =   "0"
               Top             =   240
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1980
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   6
               Tag             =   "0"
               Top             =   600
               Width           =   420
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1980
               MaxLength       =   10
               TabIndex        =   9
               Tag             =   "0"
               Top             =   960
               Width           =   1200
            End
            Begin VB.TextBox TxtNatBaseCred 
               Alignment       =   2  'Center
               Enabled         =   0   'False
               Height          =   315
               Left            =   1980
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   11
               Tag             =   "0"
               Top             =   1320
               Width           =   420
            End
            Begin VB.TextBox TxtIdentBemImob 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1980
               MaxLength       =   2
               TabIndex        =   14
               Tag             =   "0"
               ToolTipText     =   "01-Edificações e Benfeitorias  03-Instalações 04-Máquinas 05-Equipamentos 06-Veículos 99-Outros"
               Top             =   1680
               Width           =   420
            End
            Begin VB.TextBox TxtIndOrigCred 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5100
               MaxLength       =   1
               TabIndex        =   16
               Tag             =   "0"
               ToolTipText     =   "0-Mercado Interno 1-Mercado Externo"
               Top             =   1680
               Width           =   250
            End
            Begin VB.TextBox TxtIndUtilBemImob 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   8070
               MaxLength       =   1
               TabIndex        =   18
               Tag             =   "0"
               ToolTipText     =   "1-Venda 2-Serviços 3-Locação 9-Outros"
               Top             =   1680
               Width           =   250
            End
            Begin VB.TextBox TxtVlrOperAquis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1980
               MaxLength       =   16
               TabIndex        =   20
               Tag             =   "0"
               Top             =   2010
               Width           =   1920
            End
            Begin VB.TextBox TxtParcOperNaoBcCred 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1980
               MaxLength       =   16
               TabIndex        =   22
               Tag             =   "0"
               Top             =   2370
               Width           =   1920
            End
            Begin VB.TextBox TxtVlrBaseCred 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1980
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   24
               Tag             =   "0"
               Top             =   2730
               Width           =   1920
            End
            Begin VB.TextBox TxtIndNumParc 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1980
               MaxLength       =   1
               TabIndex        =   26
               Tag             =   "0"
               ToolTipText     =   "1-Integral 2-12 meses 3-24 meses 4-48 meses 5-6 meses 9-outras "
               Top             =   3090
               Width           =   250
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   120
               TabIndex        =   3
               Top             =   210
               Width           =   690
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   120
               TabIndex        =   5
               Top             =   570
               Width           =   720
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2445
               TabIndex        =   7
               Top             =   600
               Width           =   5895
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   120
               TabIndex        =   8
               Top             =   930
               Width           =   420
            End
            Begin VB.Label LblNatBaseCred 
               AutoSize        =   -1  'True
               Caption         =   "&Nat.Base Cred :"
               Height          =   210
               Left            =   120
               TabIndex        =   10
               Top             =   1290
               Width           =   1140
            End
            Begin VB.Label LblNatBaseCredDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2445
               TabIndex        =   12
               Top             =   1320
               Width           =   5895
            End
            Begin VB.Label LblIdentBemImob 
               AutoSize        =   -1  'True
               Caption         =   "&Ident.Bem Imob :"
               Height          =   210
               Left            =   120
               TabIndex        =   13
               Top             =   1650
               Width           =   1170
            End
            Begin VB.Label LblIndOrigCred 
               AutoSize        =   -1  'True
               Caption         =   "&Ind.Orig.Cred :"
               Height          =   210
               Left            =   3930
               TabIndex        =   15
               Top             =   1680
               Width           =   1035
            End
            Begin VB.Label LblIndUtilBemImob 
               AutoSize        =   -1  'True
               Caption         =   "&Ind.Util.Bem Imob :"
               Height          =   210
               Left            =   6495
               TabIndex        =   17
               Top             =   1680
               Width           =   1290
            End
            Begin VB.Label LblVlrOperAquis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Oper Aquis :"
               Height          =   210
               Left            =   120
               TabIndex        =   19
               Top             =   1980
               Width           =   1170
            End
            Begin VB.Label LblParcOperNaoBcCred 
               AutoSize        =   -1  'True
               Caption         =   "&Parc.Oper.Nao Bc.Cred :"
               Height          =   210
               Left            =   120
               TabIndex        =   21
               Top             =   2340
               Width           =   1785
            End
            Begin VB.Label LblVlrBaseCred 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Base Cred :"
               Height          =   210
               Left            =   120
               TabIndex        =   23
               Top             =   2700
               Width           =   1110
            End
            Begin VB.Label LblIndNumParc 
               AutoSize        =   -1  'True
               Caption         =   "&Ind.Num.Parc :"
               Height          =   210
               Left            =   120
               TabIndex        =   25
               Top             =   3060
               Width           =   1035
            End
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   3495
            Left            =   -74850
            TabIndex        =   27
            Top             =   450
            Width           =   10905
            _Version        =   65536
            _ExtentX        =   19226
            _ExtentY        =   6174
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
            Begin VB.TextBox TxtCstPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1800
               MaxLength       =   2
               TabIndex        =   29
               Tag             =   "1"
               Top             =   240
               Width           =   420
            End
            Begin VB.TextBox TxtVlrBasePis 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   32
               Tag             =   "1"
               Top             =   600
               Width           =   1920
            End
            Begin VB.TextBox TxtAliqPis 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   9
               TabIndex        =   34
               Tag             =   "1"
               Top             =   960
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrPis 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   36
               Tag             =   "1"
               Top             =   1320
               Width           =   1920
            End
            Begin VB.TextBox TxtCstCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1800
               MaxLength       =   2
               TabIndex        =   38
               Tag             =   "1"
               Top             =   1680
               Width           =   420
            End
            Begin VB.TextBox TxtVlrBaseCofins 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   41
               Tag             =   "1"
               Top             =   2040
               Width           =   1920
            End
            Begin VB.TextBox TxtAliqCofins 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   9
               TabIndex        =   43
               Tag             =   "1"
               Top             =   2400
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrCofins 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
               Height          =   315
               Left            =   1800
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   45
               Tag             =   "1"
               Top             =   2760
               Width           =   1920
            End
            Begin VB.Label LblCstPis 
               AutoSize        =   -1  'True
               Caption         =   "&Cst Pis :"
               Height          =   210
               Left            =   120
               TabIndex        =   28
               Top             =   240
               Width           =   585
            End
            Begin VB.Label LblCstPisDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2265
               TabIndex        =   30
               Top             =   240
               Width           =   5895
            End
            Begin VB.Label LblVlrBasePis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Base Pis :"
               Height          =   210
               Left            =   120
               TabIndex        =   31
               Top             =   600
               Width           =   975
            End
            Begin VB.Label LblAliqPis 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq.Pis :"
               Height          =   210
               Left            =   120
               TabIndex        =   33
               Top             =   960
               Width           =   615
            End
            Begin VB.Label LblVlrPis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Pis :"
               Height          =   210
               Left            =   120
               TabIndex        =   35
               Top             =   1320
               Width           =   555
            End
            Begin VB.Label LblCstCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Cst Cofins :"
               Height          =   210
               Left            =   120
               TabIndex        =   37
               Top             =   1680
               Width           =   840
            End
            Begin VB.Label LblCstCofinsDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2265
               TabIndex        =   39
               Top             =   1680
               Width           =   5895
            End
            Begin VB.Label LblVlrBaseCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Base Cofins :"
               Height          =   210
               Left            =   120
               TabIndex        =   40
               Top             =   2040
               Width           =   1230
            End
            Begin VB.Label LblAliqCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq.Cofins :"
               Height          =   210
               Left            =   120
               TabIndex        =   42
               Top             =   2400
               Width           =   870
            End
            Begin VB.Label LblVlrCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Cofins :"
               Height          =   210
               Left            =   120
               TabIndex        =   44
               Top             =   2760
               Width           =   810
            End
         End
         Begin Threed.SSFrame SSFrame3 
            Height          =   3500
            Left            =   -74850
            TabIndex        =   46
            Top             =   450
            Width           =   10900
            _Version        =   65536
            _ExtentX        =   19226
            _ExtentY        =   6174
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
            Begin VB.TextBox TxtContaContabil 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1485
               MaxLength       =   20
               TabIndex        =   51
               Tag             =   "2"
               Top             =   870
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao 
               Height          =   315
               Left            =   3795
               MaxLength       =   50
               TabIndex        =   52
               Tag             =   "2"
               Top             =   870
               Width           =   7005
            End
            Begin VB.TextBox TxtConta 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1485
               MaxLength       =   19
               TabIndex        =   48
               Tag             =   "2"
               Top             =   510
               Width           =   2280
            End
            Begin VB.TextBox TxtDescBemImob 
               Height          =   675
               Left            =   1485
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   54
               Tag             =   "2"
               Top             =   1200
               Width           =   9000
            End
            Begin VB.Label LblContaContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   120
               TabIndex        =   50
               Top             =   870
               Width           =   1125
            End
            Begin VB.Label LblConta 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   120
               TabIndex        =   47
               Top             =   510
               Width           =   1200
            End
            Begin VB.Label LblContaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3795
               TabIndex        =   49
               Top             =   510
               Width           =   7005
            End
            Begin VB.Label LblDescBemImob 
               AutoSize        =   -1  'True
               Caption         =   "&Desc Bem Imob :"
               Height          =   210
               Left            =   120
               TabIndex        =   53
               Top             =   1200
               Width           =   1200
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   55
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
         TabIndex        =   56
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF130.frx":035E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   57
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF130.frx":0AB0
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   58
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
         TabIndex        =   59
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF130.frx":1202
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   60
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF130.frx":1954
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   61
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofinsF130.frx":20A6
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   62
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   63
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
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
         Left            =   10740
         Top             =   5370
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
               Picture         =   "FrmLivSpedPisCofinsF130.frx":2640
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":295C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":2C78
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":2F94
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":3870
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":3B8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":3FE0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":4434
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF130.frx":4750
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   65
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofinsF130.frx":4A6A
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
         TabIndex        =   66
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   64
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
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsF130"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsF130 As Recordset
Dim TblLivSpedPisCofinsF130Aux As Recordset
Dim Registro As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    TabNavegacao.Enabled = False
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
    TabNavegacao.Enabled = True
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
    TxtNatBaseCred.Enabled = True
    TxtIdentBemImob.Enabled = True
    TxtIndOrigCred.Enabled = True
    TxtIndUtilBemImob.Enabled = True
    TxtVlrOperAquis.Enabled = True
    TxtParcOperNaoBcCred.Enabled = True
    TxtVlrBaseCred.Enabled = True
    TxtIndNumParc.Enabled = True
    TxtCstPis.Enabled = True
    TxtVlrBasePis.Enabled = True
    TxtAliqPis.Enabled = True
    TxtVlrPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtVlrBaseCofins.Enabled = True
    TxtAliqCofins.Enabled = True
    TxtVlrCofins.Enabled = True
    TxtConta.Enabled = True
    TxtContaContabil.Enabled = True
    TxtContaDescricao.Enabled = True
    TxtDescBemImob.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtNatBaseCred.Enabled = False
    TxtIdentBemImob.Enabled = False
    TxtIndOrigCred.Enabled = False
    TxtIndUtilBemImob.Enabled = False
    TxtVlrOperAquis.Enabled = False
    TxtParcOperNaoBcCred.Enabled = False
    TxtVlrBaseCred.Enabled = False
    TxtIndNumParc.Enabled = False
    TxtCstPis.Enabled = False
    TxtVlrBasePis.Enabled = False
    TxtAliqPis.Enabled = False
    TxtVlrPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtVlrBaseCofins.Enabled = False
    TxtAliqCofins.Enabled = False
    TxtVlrCofins.Enabled = False
    TxtConta.Enabled = False
    TxtContaContabil.Enabled = False
    TxtContaDescricao.Enabled = False
    TxtDescBemImob.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsF130.EOF Or TblLivSpedPisCofinsF130.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofinsF130 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsF130("Registro"))
    Set TblLivSpedPisCofinsF130Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsF130Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsF130Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofinsF130Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("NatBaseCred"))) Then TxtNatBaseCred = Trim(TblLivSpedPisCofinsF130Aux("NatBaseCred")) Else TxtNatBaseCred = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("IdentBemImob"))) Then TxtIdentBemImob = Trim(TblLivSpedPisCofinsF130Aux("IdentBemImob")) Else TxtIdentBemImob = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("IndOrigCred"))) Then TxtIndOrigCred = Trim(TblLivSpedPisCofinsF130Aux("IndOrigCred")) Else TxtIndOrigCred = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("IndUtilBemImob"))) Then TxtIndUtilBemImob = Trim(TblLivSpedPisCofinsF130Aux("IndUtilBemImob")) Else TxtIndUtilBemImob = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrOperAquis"))) Then TxtVlrOperAquis = MFormat(TblLivSpedPisCofinsF130Aux("VlrOperAquis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("ParcOperNaoBcCred"))) Then TxtParcOperNaoBcCred = MFormat(TblLivSpedPisCofinsF130Aux("ParcOperNaoBcCred"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrBaseCred"))) Then TxtVlrBaseCred = MFormat(TblLivSpedPisCofinsF130Aux("VlrBaseCred"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("IndNumParc"))) Then TxtIndNumParc = Trim(TblLivSpedPisCofinsF130Aux("IndNumParc")) Else TxtIndNumParc = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("CstPis"))) Then TxtCstPis = Trim(TblLivSpedPisCofinsF130Aux("CstPis")) Else TxtCstPis = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrBasePis"))) Then TxtVlrBasePis = MFormat(TblLivSpedPisCofinsF130Aux("VlrBasePis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("AliqPis"))) Then TxtAliqPis = MFormat(TblLivSpedPisCofinsF130Aux("AliqPis"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrPis"))) Then TxtVlrPis = MFormat(TblLivSpedPisCofinsF130Aux("VlrPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("CstCofins"))) Then TxtCstCofins = Trim(TblLivSpedPisCofinsF130Aux("CstCofins")) Else TxtCstCofins = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrBaseCofins"))) Then TxtVlrBaseCofins = MFormat(TblLivSpedPisCofinsF130Aux("VlrBaseCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("AliqCofins"))) Then TxtAliqCofins = MFormat(TblLivSpedPisCofinsF130Aux("AliqCofins"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("VlrCofins"))) Then TxtVlrCofins = MFormat(TblLivSpedPisCofinsF130Aux("VlrCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("Conta"))) Then TxtConta = Trim(TblLivSpedPisCofinsF130Aux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("ContaContabil"))) Then TxtContaContabil = Trim(TblLivSpedPisCofinsF130Aux("ContaContabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("ContaDescricao"))) Then TxtContaDescricao = Trim(TblLivSpedPisCofinsF130Aux("ContaDescricao")) Else TxtContaDescricao = ""
    If Not (IsNull(TblLivSpedPisCofinsF130Aux("DescBemImob"))) Then TxtDescBemImob = Trim(TblLivSpedPisCofinsF130Aux("DescBemImob")) Else TxtDescBemImob = ""
    DescricaoEmpresa
    DescricaoNatBaseCred
    DescricaoCstPis
    DescricaoCstCofins
    DescricaoConta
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
    Calculo
    Botao_Gravar
    ' If Opcao = "I" Or Opcao = "A" Then
    '    Gravar_Tabela
    ' End If
    'If Opcao = "I" Then
    '    Opcao = "A"
    '    Gravar.Caption = "&Alterar"
    'End If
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
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "NatBaseCred": CpoTxt(NCpo) = TxtNatBaseCred: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IdentBemImob": CpoTxt(NCpo) = TxtIdentBemImob: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndOrigCred": CpoTxt(NCpo) = TxtIndOrigCred: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndUtilBemImob": CpoTxt(NCpo) = TxtIndUtilBemImob: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrOperAquis": CpoTxt(NCpo) = TxtVlrOperAquis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ParcOperNaoBcCred": CpoTxt(NCpo) = TxtParcOperNaoBcCred: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseCred": CpoTxt(NCpo) = TxtVlrBaseCred: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndNumParc": CpoTxt(NCpo) = TxtIndNumParc: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBasePis": CpoTxt(NCpo) = TxtVlrBasePis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqPis": CpoTxt(NCpo) = TxtAliqPis: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrPis": CpoTxt(NCpo) = TxtVlrPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseCofins": CpoTxt(NCpo) = TxtVlrBaseCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqCofins": CpoTxt(NCpo) = TxtAliqCofins: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrCofins": CpoTxt(NCpo) = TxtVlrCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A19"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaContabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaDescricao": CpoTxt(NCpo) = TxtContaDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescBemImob": CpoTxt(NCpo) = TxtDescBemImob: CpoMas(NCpo) = "A100"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofinsF130 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofinsF130(" + Chr(13)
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
        SQL = "UPDATE LivSpedPisCofinsF130 SET " + Chr(13)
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
    TabNavegacao.Tab = 0
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtNatBaseCred = ""
    TxtIdentBemImob = ""
    TxtIndOrigCred = ""
    TxtIndUtilBemImob = ""
    TxtVlrOperAquis = ""
    TxtParcOperNaoBcCred = ""
    TxtVlrBaseCred = ""
    TxtIndNumParc = ""
    TxtCstPis = ""
    TxtVlrBasePis = ""
    TxtAliqPis = ""
    TxtVlrPis = ""
    TxtCstCofins = ""
    TxtVlrBaseCofins = ""
    TxtAliqCofins = ""
    TxtVlrCofins = ""
    TxtConta = ""
    TxtContaContabil = ""
    TxtContaDescricao = ""
    TxtDescBemImob = ""
    LblEmpresaDescricao.Caption = ""
    LblNatBaseCredDescricao.Caption = ""
    LblCstPisDescricao.Caption = ""
    LblCstCofinsDescricao.Caption = ""
    LblContaDescricao.Caption = ""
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
        'If TxtNatBaseCred  = "" Then TxtNatBaseCred.SetFocus : Exit Sub
        'If TxtIdentBemImob  = "" Then TxtIdentBemImob.SetFocus : Exit Sub
        'If TxtIndOrigCred  = "" Then TxtIndOrigCred.SetFocus : Exit Sub
        'If TxtIndUtilBemImob  = "" Then TxtIndUtilBemImob.SetFocus : Exit Sub
        'If TxtVlrOperAquis  = "" Then TxtVlrOperAquis.SetFocus : Exit Sub
        'If TxtParcOperNaoBcCred  = "" Then TxtParcOperNaoBcCred.SetFocus : Exit Sub
        'If TxtVlrBaseCred  = "" Then TxtVlrBaseCred.SetFocus : Exit Sub
        'If TxtIndNumParc  = "" Then TxtIndNumParc.SetFocus : Exit Sub
        'If TxtCstPis  = "" Then TxtCstPis.SetFocus : Exit Sub
        'If TxtVlrBasePis  = "" Then TxtVlrBasePis.SetFocus : Exit Sub
        'If TxtAliqPis  = "" Then TxtAliqPis.SetFocus : Exit Sub
        'If TxtVlrPis  = "" Then TxtVlrPis.SetFocus : Exit Sub
        'If TxtCstCofins  = "" Then TxtCstCofins.SetFocus : Exit Sub
        'If TxtVlrBaseCofins  = "" Then TxtVlrBaseCofins.SetFocus : Exit Sub
        'If TxtAliqCofins  = "" Then TxtAliqCofins.SetFocus : Exit Sub
        'If TxtVlrCofins  = "" Then TxtVlrCofins.SetFocus : Exit Sub
         If TxtConta = "" Then TabNavegacao.Tab = 2: TxtConta.SetFocus: Exit Sub
         If TxtContaContabil <> "" And TxtContaDescricao = "" Then TabNavegacao.Tab = 2: TxtContaDescricao.SetFocus: Exit Sub
         If TxtContaDescricao <> "" And TxtContaContabil = "" Then TabNavegacao.Tab = 2: TxtContaContabil.SetFocus: Exit Sub
        'If TxtDescBemImob  = "" Then TxtDescBemImob.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub

Private Sub TabNavegacao_Click(PreviousTab As Integer)
    Calculo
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsF130.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsF130"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofinsF130.Show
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
            SQL = "SELECT Registro FROM CadLivSpedPisCofinsF130 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsF130 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsF130.EOF) Then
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
    TblLivSpedPisCofinsF130.MoveFirst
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
    If TblLivSpedPisCofinsF130.BOF Then Exit Sub
    TblLivSpedPisCofinsF130.MovePrevious
    If TblLivSpedPisCofinsF130.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsF130.EOF Then Exit Sub
    TblLivSpedPisCofinsF130.MoveNext
    If TblLivSpedPisCofinsF130.EOF Then Exit Sub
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
    TblLivSpedPisCofinsF130.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsF130.AbsolutePosition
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
    TblLivSpedPisCofinsF130.MoveFirst
    TblLivSpedPisCofinsF130.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF130"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF130"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsF130 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF130.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF130"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF130"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsF130 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF130.MoveFirst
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
        SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsF130 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
    Else
        TxtRegistro.Locked = False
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
        FrmGridLivSpedPisCofinsF130.Show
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
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofinsF130 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsF130 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsF130.EOF) Then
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
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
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
Private Sub TxtNatBaseCred_GotFocus()
    If TxtRegistro <> "" Then TxtNatBaseCred = "10"
    MensStatusBar "[F1]-Grid"
    TxtNatBaseCred.SelStart = 0
    TxtNatBaseCred.SelLength = Len(TxtNatBaseCred)
    TxtNatBaseCred.BackColor = &H80000016
End Sub
Private Sub TxtNatBaseCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNatBaseCred = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtNatBaseCred
        FrmGridLivsPedPisCofinsBaseCalc.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNatBaseCred_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNatBaseCred_LostFocus()
    TxtNatBaseCred.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtNatBaseCred) <> 0 Then
        TxtNatBaseCred = MFormat(TxtNatBaseCred, "##")
        DescricaoNatBaseCred
    End If
End Sub
Private Sub DescricaoNatBaseCred()
    If TxtNatBaseCred = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivsPedPisCofinsBaseCalc WHERE Codigo = " + MSqlStr(TxtNatBaseCred)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblNatBaseCredDescricao.Caption = TblCons("Nome")
    Else
        LblNatBaseCredDescricao.Caption = ""
        If TxtNatBaseCred <> "" Then
            MsgBox "NatBaseCred Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtNatBaseCred = ""
            TxtNatBaseCred.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIdentBemImob_GotFocus()
    TxtIdentBemImob.SelStart = 0
    TxtIdentBemImob.SelLength = Len(TxtIdentBemImob)
    TxtIdentBemImob.BackColor = &H80000016
End Sub
Private Sub TxtIdentBemImob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIdentBemImob_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIdentBemImob_LostFocus()
    TxtIdentBemImob.BackColor = &H80000005
    If Len(TxtIdentBemImob) <> 0 Then
        TxtIdentBemImob = MFormat(TxtIdentBemImob, "##")
        If Not (TxtIdentBemImob = "01" Or TxtIdentBemImob = "03" Or TxtIdentBemImob = "04" Or TxtIdentBemImob = "05" Or TxtIdentBemImob = "06" Or TxtIdentBemImob = "99") Then
            TxtIdentBemImob.SetFocus
        End If
    End If
End Sub
Private Sub TxtIndOrigCred_GotFocus()
    TxtIndOrigCred.SelStart = 0
    TxtIndOrigCred.SelLength = Len(TxtIndOrigCred)
    TxtIndOrigCred.BackColor = &H80000016
End Sub
Private Sub TxtIndOrigCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndOrigCred_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndOrigCred_LostFocus()
    TxtIndOrigCred.BackColor = &H80000005
    If Len(TxtIndOrigCred) <> 0 Then
        TxtIndOrigCred = MFormat(TxtIndOrigCred, "#")
    End If
End Sub
Private Sub TxtIndUtilBemImob_GotFocus()
    TxtIndUtilBemImob.SelStart = 0
    TxtIndUtilBemImob.SelLength = Len(TxtIndUtilBemImob)
    TxtIndUtilBemImob.BackColor = &H80000016
End Sub
Private Sub TxtIndUtilBemImob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndUtilBemImob_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("1") Or KeyAscii = Asc("2") Or KeyAscii = Asc("3") Or KeyAscii = Asc("9")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndUtilBemImob_LostFocus()
    TxtIndUtilBemImob.BackColor = &H80000005
    If Len(TxtIndUtilBemImob) <> 0 Then
        TxtIndUtilBemImob = MFormat(TxtIndUtilBemImob, "#")
    End If
End Sub
Private Sub TxtVlrOperAquis_GotFocus()
    TxtVlrOperAquis.SelStart = 0
    TxtVlrOperAquis.SelLength = Len(TxtVlrOperAquis)
    TxtVlrOperAquis.BackColor = &H80000016
End Sub
Private Sub TxtVlrOperAquis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrOperAquis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrOperAquis_LostFocus()
    TxtVlrOperAquis.BackColor = &H80000005
    If Len(TxtVlrOperAquis) <> 0 Then
       TxtVlrOperAquis = MFormat(TxtVlrOperAquis, "999999999999#,##")
       Calculo
    End If
End Sub
Private Sub TxtParcOperNaoBcCred_GotFocus()
    TxtParcOperNaoBcCred.SelStart = 0
    TxtParcOperNaoBcCred.SelLength = Len(TxtParcOperNaoBcCred)
    TxtParcOperNaoBcCred.BackColor = &H80000016
End Sub
Private Sub TxtParcOperNaoBcCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParcOperNaoBcCred_KeyPress(KeyAscii As Integer)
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
Private Sub TxtParcOperNaoBcCred_LostFocus()
    TxtParcOperNaoBcCred.BackColor = &H80000005
    If Len(TxtParcOperNaoBcCred) <> 0 Then
        TxtParcOperNaoBcCred = MFormat(TxtParcOperNaoBcCred, "999999999999#,##")
        Calculo
    End If
End Sub
Private Sub TxtVlrBaseCred_GotFocus()
    TxtVlrBaseCred.SelStart = 0
    TxtVlrBaseCred.SelLength = Len(TxtVlrBaseCred)
    TxtVlrBaseCred.BackColor = &H80000016
End Sub
Private Sub TxtVlrBaseCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBaseCred_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrBaseCred_LostFocus()
    TxtVlrBaseCred.BackColor = &H80000005
    If Len(TxtVlrBaseCred) <> 0 Then
        TxtVlrBaseCred = MFormat(TxtVlrBaseCred, "999999999999#,##")
    End If
End Sub
Private Sub Calculo()
    If MVal(TxtVlrOperAquis) = 0 Then
        TxtVlrOperAquis = ""
        TxtParcOperNaoBcCred = ""
        TxtVlrBaseCred = ""
        
        TxtVlrBasePis = ""
        TxtAliqPis = ""
        TxtVlrPis = ""
        TxtVlrBaseCofins = ""
        TxtAliqCofins = ""
        TxtVlrCofins = ""
    Else
        TxtVlrBaseCred = MFormat(MVal(TxtVlrOperAquis) - MVal(TxtParcOperNaoBcCred), "999999999999#,##")
        If TxtIndNumParc = "1" Then VlrBase = TxtVlrBaseCred
        If TxtIndNumParc = "2" Then VlrBase = MFormat(MVal(TxtVlrBaseCred) / 12, "999999999999#,##")
        If TxtIndNumParc = "3" Then VlrBase = MFormat(MVal(TxtVlrBaseCred) / 24, "999999999999#,##")
        If TxtIndNumParc = "4" Then VlrBase = MFormat(MVal(TxtVlrBaseCred) / 48, "999999999999#,##")
        If TxtIndNumParc = "5" Then VlrBase = MFormat(MVal(TxtVlrBaseCred) / 36, "999999999999#,##")
        TxtVlrBasePis = MFormat(MVal(VlrBase), "999999999999#,##")
        TxtAliqPis = MFormat(1.65, "999#,####")
        TxtVlrPis = MFormat(MVal(TxtVlrBasePis) * 1.65 / 100, "999999999999#,##")
        TxtVlrBaseCofins = MFormat(MVal(VlrBase), "999999999999#,##")
        TxtAliqCofins = MFormat(7.6, "999#,####")
        TxtVlrCofins = MFormat(MVal(TxtVlrBaseCofins) * 7.6 / 100, "999999999999#,##")
    End If
End Sub
Private Sub TxtIndNumParc_GotFocus()
    TxtIndNumParc.SelStart = 0
    TxtIndNumParc.SelLength = Len(TxtIndNumParc)
    TxtIndNumParc.BackColor = &H80000016
End Sub
Private Sub TxtIndNumParc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtIndNumParc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        TabNavegacao.Tab = 1
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("1") Or KeyAscii = Asc("2") Or KeyAscii = Asc("3") Or KeyAscii = Asc("4") Or KeyAscii = Asc("5")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndNumParc_LostFocus()
    TxtIndNumParc.BackColor = &H80000005
    Calculo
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
        FGrid = True
        Set Foco = Me.TxtCstPis
        FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 0: Sendkeys "+{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCstPis_LostFocus()
    TxtCstPis.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstPis) <> 0 Then
        TxtCstPis = MFormat(TxtCstPis, "##")
        DescricaoCstPis
    End If
End Sub
Private Sub DescricaoCstPis()
    If TxtCstPis = "" Then Exit Sub
    If TxtCstPis < "50" Or TxtCstPis > "56" Then
        MsgBox "Informar CstPis Somente de Entrada 50/56", vbExclamation, "Atenção"
        TxtCstPis = ""
        TxtCstPis.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM LivStributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstPisDescricao.Caption = TblCons("Descricao")
    Else
        LblCstPisDescricao.Caption = ""
        If TxtCstPis <> "" Then
            MsgBox "CstPis Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCstPis = ""
            TxtCstPis.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlrBasePis_GotFocus()
    TxtVlrBasePis.SelStart = 0
    TxtVlrBasePis.SelLength = Len(TxtVlrBasePis)
    TxtVlrBasePis.BackColor = &H80000016
End Sub
Private Sub TxtVlrBasePis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBasePis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrBasePis_LostFocus()
    TxtVlrBasePis.BackColor = &H80000005
    If Len(TxtVlrBasePis) <> 0 Then
        TxtVlrBasePis = MFormat(TxtVlrBasePis, "999999999999#,##")
        TxtAliqPis.SetFocus
    End If
End Sub
Private Sub TxtAliqPis_GotFocus()
    If Trim(TxtAliqPis) = "" Then TxtAliqPis = "1,65"
    TxtAliqPis.SelStart = 0
    TxtAliqPis.SelLength = Len(TxtAliqPis)
    TxtAliqPis.BackColor = &H80000016
End Sub
Private Sub TxtAliqPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliqPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAliqPis_LostFocus()
    TxtAliqPis.BackColor = &H80000005
    If Len(TxtAliqPis) <> 0 Then
        TxtAliqPis = MFormat(TxtAliqPis, "999#,####")
        TxtVlrPis.SetFocus
    End If
End Sub
Private Sub TxtVlrPis_GotFocus()
    TxtVlrPis = MFormat(MVal(TxtVlrBasePis) * MVal(TxtAliqPis) / 100, "999999999999#,##")
    TxtVlrPis.SelStart = 0
    TxtVlrPis.SelLength = Len(TxtVlrPis)
    TxtVlrPis.BackColor = &H80000016
End Sub
Private Sub TxtVlrPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrPis_LostFocus()
    TxtVlrPis.BackColor = &H80000005
    If Len(TxtVlrPis) <> 0 Then
        TxtVlrPis = MFormat(TxtVlrPis, "999999999999#,##")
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
        FGrid = True
        Set Foco = Me.TxtCstCofins
        FrmGridLivSTributariaPisCofins.Show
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCstCofins_LostFocus()
    TxtCstCofins.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstCofins) <> 0 Then
        TxtCstCofins = MFormat(TxtCstCofins, "##")
        DescricaoCstCofins
    End If
End Sub
Private Sub DescricaoCstCofins()
    If TxtCstCofins = "" Then Exit Sub
    If TxtCstCofins < "50" Or TxtCstCofins > "56" Then
        MsgBox "Informar CstCofins Somente de Entrada 50/56", vbExclamation, "Atenção"
        TxtCstCofins = ""
        TxtCstCofins.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM LivStributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstCofinsDescricao.Caption = TblCons("Descricao")
    Else
        LblCstCofinsDescricao.Caption = ""
        If TxtCstCofins <> "" Then
            MsgBox "CstCofins Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCstCofins = ""
            TxtCstCofins.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlrBaseCofins_GotFocus()
    TxtVlrBaseCofins.SelStart = 0
    TxtVlrBaseCofins.SelLength = Len(TxtVlrBaseCofins)
    TxtVlrBaseCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlrBaseCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBaseCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrBaseCofins_LostFocus()
    TxtVlrBaseCofins.BackColor = &H80000005
    If Len(TxtVlrBaseCofins) <> 0 Then
        TxtVlrBaseCofins = MFormat(TxtVlrBaseCofins, "999999999999#,##")
        TxtAliqCofins.SetFocus
    End If
End Sub
Private Sub TxtAliqCofins_GotFocus()
    If Trim(TxtAliqCofins) = "" Then TxtAliqCofins = "7,60"
    TxtAliqCofins.SelStart = 0
    TxtAliqCofins.SelLength = Len(TxtAliqCofins)
    TxtAliqCofins.BackColor = &H80000016
End Sub
Private Sub TxtAliqCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliqCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAliqCofins_LostFocus()
    TxtAliqCofins.BackColor = &H80000005
    If Len(TxtAliqCofins) <> 0 Then
        TxtAliqCofins = MFormat(TxtAliqCofins, "999#,####")
        TxtVlrCofins.SetFocus
    End If
End Sub
Private Sub TxtVlrCofins_GotFocus()
    TxtVlrCofins = MFormat(MVal(TxtVlrBaseCofins) * MVal(TxtAliqCofins) / 100, "999999999999#,##")
    TxtVlrCofins.SelStart = 0
    TxtVlrCofins.SelLength = Len(TxtVlrCofins)
    TxtVlrCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlrCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 2: Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrCofins_KeyPress(KeyAscii As Integer)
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
        TabNavegacao.Tab = 2
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrCofins_LostFocus()
    TxtVlrCofins.BackColor = &H80000005
    If Len(TxtVlrCofins) <> 0 Then
        TxtVlrCofins = MFormat(TxtVlrCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtConta
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConta) <> 0 Then
        DescricaoConta
    End If
End Sub
Private Sub DescricaoConta()
    If TxtConta = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaDescricao.Caption = TblCons("Descricao")
    Else
        LblContaDescricao.Caption = ""
        If TxtConta <> "" Then
            MsgBox "Conta Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtConta = ""
            TxtConta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtContaContabil_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtContaContabil.SelStart = 0
    TxtContaContabil.SelLength = Len(TxtContaContabil)
    TxtContaContabil.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtContaContabil = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtContaContabil
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil_LostFocus()
    TxtContaContabil.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtContaContabil) = "" Then
       TxtContaContabilDescricao = ""
    End If
End Sub
Private Sub TxtContaDescricao_GotFocus()
    TxtContaDescricao.SelStart = 0
    TxtContaDescricao.SelLength = Len(TxtContaDescricao)
    TxtContaDescricao.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao_LostFocus()
    TxtContaDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtDescBemImob_GotFocus()
    TxtDescBemImob.SelStart = 0
    TxtDescBemImob.SelLength = Len(TxtDescBemImob)
    TxtDescBemImob.BackColor = &H80000016
End Sub
Private Sub TxtDescBemImob_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescBemImob_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Botao_Gravar
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescBemImob_LostFocus()
    TxtDescBemImob.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
