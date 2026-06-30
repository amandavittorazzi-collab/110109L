VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivSpedPisCofinsF150 
   Caption         =   "Cadastro do Registro F150-Estoque de Abertura"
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
   Icon            =   "FrmLivSpedPisCofinsF150.frx":0000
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
         Height          =   4275
         Left            =   30
         TabIndex        =   1
         Top             =   120
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7541
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmLivSpedPisCofinsF150.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "SSFrame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Pis e Cofins"
         TabPicture(1)   =   "FrmLivSpedPisCofinsF150.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSFrame2"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Dados Auxiliares"
         TabPicture(2)   =   "FrmLivSpedPisCofinsF150.frx":0342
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
               Left            =   1890
               MaxLength       =   10
               TabIndex        =   4
               Tag             =   "0"
               Top             =   270
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1890
               MaxLength       =   2
               TabIndex        =   6
               Tag             =   "0"
               Top             =   630
               Width           =   420
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1890
               MaxLength       =   10
               TabIndex        =   9
               Tag             =   "0"
               Top             =   990
               Width           =   1200
            End
            Begin VB.TextBox TxtNatBaseCred 
               Alignment       =   2  'Center
               Enabled         =   0   'False
               Height          =   315
               Left            =   1890
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   11
               Tag             =   "0"
               Top             =   1350
               Width           =   420
            End
            Begin VB.TextBox TxtVlrTotEst 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1890
               MaxLength       =   16
               TabIndex        =   14
               Tag             =   "0"
               Top             =   1710
               Width           =   1920
            End
            Begin VB.TextBox TxtEstImp 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1890
               MaxLength       =   16
               TabIndex        =   16
               Tag             =   "0"
               Top             =   2070
               Width           =   1920
            End
            Begin VB.TextBox TxtVlrBaseEst 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1890
               MaxLength       =   16
               TabIndex        =   18
               Tag             =   "0"
               Top             =   2430
               Width           =   1920
            End
            Begin VB.TextBox TxtVlrBaseMenEst 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1890
               MaxLength       =   16
               TabIndex        =   20
               Tag             =   "0"
               Top             =   2790
               Width           =   1920
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   150
               TabIndex        =   3
               Top             =   270
               Width           =   690
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   150
               TabIndex        =   5
               Top             =   630
               Width           =   720
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2355
               TabIndex        =   7
               Top             =   630
               Width           =   5895
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   150
               TabIndex        =   8
               Top             =   990
               Width           =   420
            End
            Begin VB.Label LblNatBaseCred 
               AutoSize        =   -1  'True
               Caption         =   "&Nat.Base Cred :"
               Height          =   210
               Left            =   150
               TabIndex        =   10
               Top             =   1350
               Width           =   1140
            End
            Begin VB.Label LblNatBaseCredDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2355
               TabIndex        =   12
               Top             =   1350
               Width           =   5895
            End
            Begin VB.Label LblVlrTotEst 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Tot.Est :"
               Height          =   210
               Left            =   150
               TabIndex        =   13
               Top             =   1710
               Width           =   840
            End
            Begin VB.Label LblEstImp 
               AutoSize        =   -1  'True
               Caption         =   "&Est.Imp :"
               Height          =   210
               Left            =   150
               TabIndex        =   15
               Top             =   2070
               Width           =   600
            End
            Begin VB.Label LblVlrBaseEst 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Base Est :"
               Height          =   210
               Left            =   150
               TabIndex        =   17
               Top             =   2430
               Width           =   990
            End
            Begin VB.Label LblVlrBaseMenEst 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Base Men.Est :"
               Height          =   210
               Left            =   150
               TabIndex        =   19
               Top             =   2790
               Width           =   1335
            End
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   3495
            Left            =   -74790
            TabIndex        =   21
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
               Left            =   1770
               MaxLength       =   2
               TabIndex        =   23
               Tag             =   "1"
               Top             =   720
               Width           =   420
            End
            Begin VB.TextBox TxtAliqPis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1770
               Locked          =   -1  'True
               MaxLength       =   9
               TabIndex        =   26
               Tag             =   "1"
               Top             =   1080
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrCredPis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1770
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   28
               Tag             =   "1"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox TxtCstCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1755
               MaxLength       =   2
               TabIndex        =   30
               Tag             =   "1"
               Top             =   1800
               Width           =   420
            End
            Begin VB.TextBox TxtAliqCofins 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1755
               Locked          =   -1  'True
               MaxLength       =   9
               TabIndex        =   33
               Tag             =   "1"
               Top             =   2160
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrCredCofins 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1755
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   35
               Tag             =   "1"
               Top             =   2520
               Width           =   1920
            End
            Begin VB.Label LblCstPis 
               AutoSize        =   -1  'True
               Caption         =   "&Cst.Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   22
               Top             =   720
               Width           =   585
            End
            Begin VB.Label LblCstPisDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2235
               TabIndex        =   24
               Top             =   720
               Width           =   5895
            End
            Begin VB.Label LblAliqPis 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq.Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   25
               Top             =   1080
               Width           =   615
            End
            Begin VB.Label LblVlrCredPis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Cred.Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   27
               Top             =   1440
               Width           =   945
            End
            Begin VB.Label LblCstCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Cst Cofins :"
               Height          =   210
               Left            =   150
               TabIndex        =   29
               Top             =   1800
               Width           =   840
            End
            Begin VB.Label LblCstCofinsDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2220
               TabIndex        =   31
               Top             =   1800
               Width           =   5895
            End
            Begin VB.Label LblAliqCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq.Cofins :"
               Height          =   210
               Left            =   165
               TabIndex        =   32
               Top             =   2160
               Width           =   870
            End
            Begin VB.Label LblVlrCreDCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr.Cred.Cofins :"
               Height          =   210
               Left            =   165
               TabIndex        =   34
               Top             =   2520
               Width           =   1200
            End
         End
         Begin Threed.SSFrame SSFrame3 
            Height          =   3500
            Left            =   -74850
            TabIndex        =   36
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
            Begin VB.TextBox TxtContaDescricao 
               Height          =   315
               Left            =   3795
               MaxLength       =   50
               TabIndex        =   44
               Tag             =   "2"
               Top             =   2310
               Width           =   7005
            End
            Begin VB.TextBox TxtContaContabil 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1485
               MaxLength       =   20
               TabIndex        =   43
               Tag             =   "2"
               Top             =   2310
               Width           =   2280
            End
            Begin VB.TextBox TxtDescEst 
               Height          =   675
               Left            =   1485
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   38
               Tag             =   "2"
               Top             =   1260
               Width           =   9000
            End
            Begin VB.TextBox TxtConta 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1485
               MaxLength       =   7
               TabIndex        =   40
               Tag             =   "2"
               Top             =   1950
               Width           =   2280
            End
            Begin VB.Label LblContaContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   120
               TabIndex        =   42
               Top             =   2310
               Width           =   1125
            End
            Begin VB.Label LblDescEst 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Est. :"
               Height          =   210
               Left            =   120
               TabIndex        =   37
               Top             =   1260
               Width           =   780
            End
            Begin VB.Label LblConta 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   120
               TabIndex        =   39
               Top             =   1950
               Width           =   510
            End
            Begin VB.Label LblContaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3795
               TabIndex        =   41
               Top             =   1950
               Width           =   7005
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   54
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
         TabIndex        =   55
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF150.frx":035E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   56
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF150.frx":0AB0
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   45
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
         TabIndex        =   46
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF150.frx":1202
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   47
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF150.frx":1954
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   48
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofinsF150.frx":20A6
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   49
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   50
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   5490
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
         Left            =   10680
         Top             =   5340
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
               Picture         =   "FrmLivSpedPisCofinsF150.frx":2640
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":295C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":2C78
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":2F94
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":3870
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":3B8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":3FE0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":4434
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF150.frx":4750
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   52
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofinsF150.frx":4A6A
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
         TabIndex        =   53
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   51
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
Attribute VB_Name = "FrmLivSpedPisCofinsF150"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsF150 As Recordset
Dim TblLivSpedPisCofinsF150Aux As Recordset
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
    TxtVlrTotEst.Enabled = True
    TxtEstImp.Enabled = True
    TxtVlrBaseEst.Enabled = True
    TxtVlrBaseMenEst.Enabled = True
    TxtCstPis.Enabled = True
    TxtAliqPis.Enabled = True
    TxtVlrCredPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtAliqCofins.Enabled = True
    TxtVlrCredCofins.Enabled = True
    TxtDescEst.Enabled = True
    TxtConta.Enabled = True
    TxtContaContabil.Enabled = True
    TxtContaDescricao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtNatBaseCred.Enabled = False
    TxtVlrTotEst.Enabled = False
    TxtEstImp.Enabled = False
    TxtVlrBaseEst.Enabled = False
    TxtVlrBaseMenEst.Enabled = False
    TxtCstPis.Enabled = False
    TxtAliqPis.Enabled = False
    TxtVlrCredPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtAliqCofins.Enabled = False
    TxtVlrCredCofins.Enabled = False
    TxtDescEst.Enabled = False
    TxtConta.Enabled = False
    TxtContaContabil.Enabled = False
    TxtContaDescricao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsF150.EOF Or TblLivSpedPisCofinsF150.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofinsF150 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsF150("Registro"))
    Set TblLivSpedPisCofinsF150Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsF150Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsF150Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofinsF150Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("NatBaseCred"))) Then TxtNatBaseCred = Trim(TblLivSpedPisCofinsF150Aux("NatBaseCred")) Else TxtNatBaseCred = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("VlrTotEst"))) Then TxtVlrTotEst = MFormat(TblLivSpedPisCofinsF150Aux("VlrTotEst"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("EstImp"))) Then TxtEstImp = MFormat(TblLivSpedPisCofinsF150Aux("EstImp"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("VlrBaseEst"))) Then TxtVlrBaseEst = MFormat(TblLivSpedPisCofinsF150Aux("VlrBaseEst"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("VlrBaseMenEst"))) Then TxtVlrBaseMenEst = MFormat(TblLivSpedPisCofinsF150Aux("VlrBaseMenEst"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("CstPis"))) Then TxtCstPis = Trim(TblLivSpedPisCofinsF150Aux("CstPis")) Else TxtCstPis = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("AliqPis"))) Then TxtAliqPis = MFormat(TblLivSpedPisCofinsF150Aux("AliqPis"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("VlrCredPis"))) Then TxtVlrCredPis = MFormat(TblLivSpedPisCofinsF150Aux("VlrCredPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("CstCofins"))) Then TxtCstCofins = Trim(TblLivSpedPisCofinsF150Aux("CstCofins")) Else TxtCstCofins = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("AliqCofins"))) Then TxtAliqCofins = MFormat(TblLivSpedPisCofinsF150Aux("AliqCofins"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("VlrCreDCofins"))) Then TxtVlrCredCofins = MFormat(TblLivSpedPisCofinsF150Aux("VlrCreDCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("DescEst"))) Then TxtDescEst = Trim(TblLivSpedPisCofinsF150Aux("DescEst")) Else TxtDescEst = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("Conta"))) Then TxtConta = Trim(TblLivSpedPisCofinsF150Aux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("ContaContabil"))) Then TxtContaContabil = Trim(TblLivSpedPisCofinsF150Aux("ContaContabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblLivSpedPisCofinsF150Aux("ContaDescricao"))) Then TxtContaDescricao = Trim(TblLivSpedPisCofinsF150Aux("ContaDescricao")) Else TxtContaDescricao = ""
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
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrTotEst": CpoTxt(NCpo) = TxtVlrTotEst: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EstImp": CpoTxt(NCpo) = TxtEstImp: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseEst": CpoTxt(NCpo) = TxtVlrBaseEst: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseMenEst": CpoTxt(NCpo) = TxtVlrBaseMenEst: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqPis": CpoTxt(NCpo) = TxtAliqPis: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrCredPis": CpoTxt(NCpo) = TxtVlrCredPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqCofins": CpoTxt(NCpo) = TxtAliqCofins: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrCreDCofins": CpoTxt(NCpo) = TxtVlrCredCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescEst": CpoTxt(NCpo) = TxtDescEst: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A19"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaContabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaDescricao": CpoTxt(NCpo) = TxtContaDescricao: CpoMas(NCpo) = "A50"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofinsF150 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofinsF150(" + Chr(13)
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
        SQL = "UPDATE LivSpedPisCofinsF150 SET " + Chr(13)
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
    TxtVlrTotEst = ""
    TxtEstImp = ""
    TxtVlrBaseEst = ""
    TxtVlrBaseMenEst = ""
    TxtCstPis = ""
    TxtAliqPis = ""
    TxtVlrCredPis = ""
    TxtCstCofins = ""
    TxtAliqCofins = ""
    TxtVlrCredCofins = ""
    TxtDescEst = ""
    TxtConta = ""
    TxtContaContabil = ""
    TxtContaDescricao = ""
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
        'If TxtVlrTotEst  = "" Then TxtVlrTotEst.SetFocus : Exit Sub
        'If TxtEstImp  = "" Then TxtEstImp.SetFocus : Exit Sub
        'If TxtVlrBaseEst  = "" Then TxtVlrBaseEst.SetFocus : Exit Sub
        'If TxtVlrBaseMenEst  = "" Then TxtVlrBaseMenEst.SetFocus : Exit Sub
        'If TxtCstPis  = "" Then TxtCstPis.SetFocus : Exit Sub
        'If TxtAliqPis  = "" Then TxtAliqPis.SetFocus : Exit Sub
        'If TxtVlrCredPis  = "" Then TxtVlrCredPis.SetFocus : Exit Sub
        'If TxtCstCofins  = "" Then TxtCstCofins.SetFocus : Exit Sub
        'If TxtAliqCofins  = "" Then TxtAliqCofins.SetFocus : Exit Sub
        'If TxtVlrCredCofins  = "" Then TxtVlrCredCofins.SetFocus : Exit Sub
        'If TxtDescEst  = "" Then TxtDescEst.SetFocus : Exit Sub
         If TxtConta = "" Then TabNavegacao.Tab = 2: TxtConta.SetFocus: Exit Sub
         If TxtContaContabil <> "" And TxtContaDescricao = "" Then TabNavegacao.Tab = 2: TxtContaDescricao.SetFocus: Exit Sub
         If TxtContaDescricao <> "" And TxtContaContabil = "" Then TabNavegacao.Tab = 2: TxtContaContabil.SetFocus: Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsF150.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsF150"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofinsF150.Show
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
            SQL = "SELECT Registro FROM CadLivSpedPisCofinsF150 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsF150 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsF150.EOF) Then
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
    TblLivSpedPisCofinsF150.MoveFirst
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
    If TblLivSpedPisCofinsF150.BOF Then Exit Sub
    TblLivSpedPisCofinsF150.MovePrevious
    If TblLivSpedPisCofinsF150.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsF150.EOF Then Exit Sub
    TblLivSpedPisCofinsF150.MoveNext
    If TblLivSpedPisCofinsF150.EOF Then Exit Sub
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
    TblLivSpedPisCofinsF150.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsF150.AbsolutePosition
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
    TblLivSpedPisCofinsF150.MoveFirst
    TblLivSpedPisCofinsF150.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF150"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF150"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsF150 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF150.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF150"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF150"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsF150 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF150.MoveFirst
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
        SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsF150 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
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
        FrmGridLivSpedPisCofinsF150.Show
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
    SQL = "SELECT Registro FROM LivSpedPisCofinsF150 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsF150 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsF150.EOF) Then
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
    If TxtRegistro <> "" Then TxtNatBaseCred = "18"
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
Private Sub TxtVlrTotEst_GotFocus()
    TxtVlrTotEst.SelStart = 0
    TxtVlrTotEst.SelLength = Len(TxtVlrTotEst)
    TxtVlrTotEst.BackColor = &H80000016
End Sub
Private Sub TxtVlrTotEst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrTotEst_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrTotEst_LostFocus()
    TxtVlrTotEst.BackColor = &H80000005
    If Len(TxtVlrTotEst) <> 0 Then
        TxtVlrTotEst = MFormat(TxtVlrTotEst, "999999999999#,##")
        Calculo
    End If
End Sub
Private Sub TxtEstImp_GotFocus()
    TxtEstImp.SelStart = 0
    TxtEstImp.SelLength = Len(TxtEstImp)
    TxtEstImp.BackColor = &H80000016
End Sub
Private Sub TxtEstImp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstImp_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEstImp_LostFocus()
    TxtEstImp.BackColor = &H80000005
    If Len(TxtEstImp) <> 0 Then
        TxtEstImp = MFormat(TxtEstImp, "999999999999#,##")
        Calculo
    End If
End Sub
Private Sub TxtVlrBaseEst_GotFocus()
    TxtVlrBaseEst.SelStart = 0
    TxtVlrBaseEst.SelLength = Len(TxtVlrBaseEst)
    TxtVlrBaseEst.BackColor = &H80000016
End Sub
Private Sub TxtVlrBaseEst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBaseEst_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrBaseEst_LostFocus()
    TxtVlrBaseEst.BackColor = &H80000005
    If Len(TxtVlrBaseEst) <> 0 Then
        TxtVlrBaseEst = MFormat(TxtVlrBaseEst, "999999999999#,##")
    End If
End Sub
Private Sub TxtVlrBaseMenEst_GotFocus()
    TxtVlrBaseMenEst.SelStart = 0
    TxtVlrBaseMenEst.SelLength = Len(TxtVlrBaseMenEst)
    TxtVlrBaseMenEst.BackColor = &H80000016
End Sub
Private Sub TxtVlrBaseMenEst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBaseMenEst_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrBaseMenEst_LostFocus()
    TxtVlrBaseMenEst.BackColor = &H80000005
    If Len(TxtVlrBaseMenEst) <> 0 Then
        TxtVlrBaseMenEst = MFormat(TxtVlrBaseMenEst, "999999999999#,##")
    End If
End Sub
Private Sub Calculo()
    If MVal(TxtVlrTotEst) = 0 Then
        TxtVlrTotEst = ""
        TxtEstImp = ""
        TxtVlrBaseEst = ""
        TxtVlrBaseMenEst = ""
        TxtAliqPis = ""
        TxtVlrCredPis = ""
        TxtAliqCofins = ""
        TxtVlrCredCofins = ""
    Else
        TxtVlrBaseEst = MFormat(MVal(TxtVlrTotEst) - MVal(TxtEstImp), "999999999999#,##")
        TxtVlrBaseMenEst = MFormat(MVal(TxtVlrBaseEst) / 12, "999999999999#,##")
        TxtAliqPis = MFormat(1.65, "999#,####")
        TxtVlrCredPis = MFormat(MVal(TxtVlrBaseMenEst) * 1.65 / 100, "999999999999#,##")
        TxtAliqCofins = MFormat(7.6, "999#,####")
        TxtVlrCredCofins = MFormat(MVal(TxtVlrBaseMenEst) * 7.6 / 100, "999999999999#,##")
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
Private Sub TxtAliqPis_GotFocus()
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
    End If
End Sub
Private Sub TxtVlrCredPis_GotFocus()
    TxtVlrCredPis.SelStart = 0
    TxtVlrCredPis.SelLength = Len(TxtVlrCredPis)
    TxtVlrCredPis.BackColor = &H80000016
End Sub
Private Sub TxtVlrCredPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrCredPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrCredPis_LostFocus()
    TxtVlrCredPis.BackColor = &H80000005
    If Len(TxtVlrCredPis) <> 0 Then
        TxtVlrCredPis = MFormat(TxtVlrCredPis, "999999999999#,##")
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
Private Sub TxtAliqCofins_GotFocus()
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
    End If
End Sub
Private Sub TxtVlrCredCofins_GotFocus()
    TxtVlrCredCofins.SelStart = 0
    TxtVlrCredCofins.SelLength = Len(TxtVlrCredCofins)
    TxtVlrCredCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlrCredCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 2: Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrCredCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrCredCofins_LostFocus()
    TxtVlrCredCofins.BackColor = &H80000005
    If Len(TxtVlrCredCofins) <> 0 Then
        TxtVlrCredCofins = MFormat(TxtVlrCredCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtDescEst_GotFocus()
    TxtDescEst.SelStart = 0
    TxtDescEst.SelLength = Len(TxtDescEst)
    TxtDescEst.BackColor = &H80000016
End Sub
Private Sub TxtDescEst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescEst_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescEst_LostFocus()
    TxtDescEst.BackColor = &H80000005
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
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
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao_LostFocus()
    TxtContaDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
