VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivsPedPisCofinsF100 
   Caption         =   "Cadastro do Registro F100-Atribuições e Créditos"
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
   Icon            =   "FrmLivsPedPisCofinsF100.frx":0000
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
      Top             =   390
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4245
         Left            =   90
         TabIndex        =   54
         Top             =   150
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   7488
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmLivsPedPisCofinsF100.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Pis e Cofins"
         TabPicture(1)   =   "FrmLivsPedPisCofinsF100.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame2"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Dados Auxiliares"
         TabPicture(2)   =   "FrmLivsPedPisCofinsF100.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame3"
         Tab(2).ControlCount=   1
         Begin VB.Frame Frame3 
            Height          =   3500
            Left            =   -74850
            TabIndex        =   40
            Top             =   450
            Width           =   10900
            Begin VB.TextBox TxtContaContabil 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   20
               TabIndex        =   50
               Tag             =   "2"
               Top             =   1950
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao 
               Height          =   315
               Left            =   3700
               MaxLength       =   50
               TabIndex        =   51
               Tag             =   "2"
               Top             =   1950
               Width           =   7000
            End
            Begin VB.TextBox TxtDescDocOper 
               Height          =   645
               Left            =   1400
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   53
               Tag             =   "2"
               Top             =   2310
               Width           =   9000
            End
            Begin VB.TextBox TxtConta 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   19
               TabIndex        =   47
               Tag             =   "2"
               Top             =   1590
               Width           =   2280
            End
            Begin VB.TextBox TxtIndorigcred 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   1
               TabIndex        =   45
               Tag             =   "2"
               ToolTipText     =   "0-Mercado Interno 1-Importação"
               Top             =   1230
               Width           =   250
            End
            Begin VB.TextBox TxtNatBaseCred 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   2
               TabIndex        =   42
               Tag             =   "2"
               Top             =   870
               Width           =   420
            End
            Begin VB.Label LblContaContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   150
               TabIndex        =   49
               Top             =   1950
               Width           =   1125
            End
            Begin VB.Label LblDescDocOper 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Doc.Oper :"
               Height          =   210
               Left            =   150
               TabIndex        =   52
               Top             =   2310
               Width           =   1200
            End
            Begin VB.Label LblContaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3700
               TabIndex        =   48
               Top             =   1590
               Width           =   7000
            End
            Begin VB.Label LblConta 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   150
               TabIndex        =   46
               Top             =   1590
               Width           =   1200
            End
            Begin VB.Label LblIndorigcred 
               AutoSize        =   -1  'True
               Caption         =   "&Ind.Orig.Cred :"
               Height          =   210
               Left            =   150
               TabIndex        =   44
               Top             =   1230
               Width           =   1035
            End
            Begin VB.Label LblNatBaseCredDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1845
               TabIndex        =   43
               Top             =   870
               Width           =   8800
            End
            Begin VB.Label LblNatBaseCred 
               AutoSize        =   -1  'True
               Caption         =   "&Nat Base Cred :"
               Height          =   210
               Left            =   150
               TabIndex        =   41
               Top             =   870
               Width           =   1140
            End
         End
         Begin VB.Frame Frame2 
            Height          =   3500
            Left            =   -74850
            TabIndex        =   21
            Top             =   450
            Width           =   10900
            Begin VB.TextBox TxtVlrCofins 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   39
               Tag             =   "1"
               Top             =   2850
               Width           =   1920
            End
            Begin VB.TextBox TxtAliqCofins 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               MaxLength       =   9
               TabIndex        =   37
               Tag             =   "1"
               Top             =   2490
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrBaseCofins 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   35
               Tag             =   "1"
               Top             =   2130
               Width           =   2160
            End
            Begin VB.TextBox TxtCstCofins 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   2
               TabIndex        =   32
               Tag             =   "1"
               Top             =   1770
               Width           =   420
            End
            Begin VB.TextBox TxtVlrPis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   30
               Tag             =   "1"
               Top             =   1410
               Width           =   1920
            End
            Begin VB.TextBox TxtAliqPis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               MaxLength       =   9
               TabIndex        =   28
               Tag             =   "1"
               Top             =   1050
               Width           =   1080
            End
            Begin VB.TextBox TxtVlrBasePis 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1350
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   26
               Tag             =   "1"
               Top             =   690
               Width           =   2160
            End
            Begin VB.TextBox TxtCstPis 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1350
               MaxLength       =   2
               TabIndex        =   23
               Tag             =   "1"
               Top             =   330
               Width           =   420
            End
            Begin VB.Label LblVlrCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr Cofins :"
               Height          =   210
               Left            =   180
               TabIndex        =   38
               Top             =   2850
               Width           =   810
            End
            Begin VB.Label LblAliqCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq Cofins :"
               Height          =   210
               Left            =   180
               TabIndex        =   36
               Top             =   2490
               Width           =   870
            End
            Begin VB.Label LblVlrBaseCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr Base Cofins :"
               Height          =   210
               Left            =   180
               TabIndex        =   34
               Top             =   2130
               Width           =   1230
            End
            Begin VB.Label LblCstCofinsDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1815
               TabIndex        =   33
               Top             =   1770
               Width           =   5895
            End
            Begin VB.Label LblCstCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Cst Cofins :"
               Height          =   210
               Left            =   180
               TabIndex        =   31
               Top             =   1770
               Width           =   840
            End
            Begin VB.Label LblVlrPis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   29
               Top             =   1410
               Width           =   555
            End
            Begin VB.Label LblAliqPis 
               AutoSize        =   -1  'True
               Caption         =   "&Aliq Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   27
               Top             =   1050
               Width           =   615
            End
            Begin VB.Label LblVlrBasePis 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr Base Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   25
               Top             =   690
               Width           =   975
            End
            Begin VB.Label LblCstPisDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1815
               TabIndex        =   24
               Top             =   330
               Width           =   5895
            End
            Begin VB.Label LblCstPis 
               AutoSize        =   -1  'True
               Caption         =   "&Cst Pis :"
               Height          =   210
               Left            =   180
               TabIndex        =   22
               Top             =   330
               Width           =   585
            End
         End
         Begin VB.Frame Frame1 
            Height          =   3500
            Left            =   150
            TabIndex        =   1
            Top             =   450
            Width           =   10900
            Begin VB.TextBox TxtNatRec 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7710
               MaxLength       =   3
               TabIndex        =   12
               Tag             =   "0"
               Top             =   1500
               Width           =   555
            End
            Begin VB.TextBox TxtVlrOper 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1500
               MaxLength       =   16
               TabIndex        =   20
               Tag             =   "0"
               Top             =   2550
               Width           =   1920
            End
            Begin VB.TextBox TxtProduto 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   7
               TabIndex        =   17
               Tag             =   "0"
               Top             =   2190
               Width           =   840
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   7
               TabIndex        =   14
               Tag             =   "0"
               Top             =   1830
               Width           =   840
            End
            Begin VB.TextBox TxtIndOper 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   10
               Tag             =   "0"
               ToolTipText     =   "0-Aquisição 1-Receita 2-Não Sujeita"
               Top             =   1470
               Width           =   250
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   10
               TabIndex        =   8
               Tag             =   "0"
               Top             =   1110
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   5
               Tag             =   "0"
               Top             =   750
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1500
               MaxLength       =   10
               TabIndex        =   3
               Tag             =   "0"
               Top             =   390
               Width           =   1200
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&NatRec :"
               Height          =   210
               Left            =   6540
               TabIndex        =   11
               Top             =   1500
               Width           =   615
            End
            Begin VB.Label LblVlrOper 
               AutoSize        =   -1  'True
               Caption         =   "&Vlr Oper :"
               Height          =   210
               Left            =   330
               TabIndex        =   19
               Top             =   2550
               Width           =   705
            End
            Begin VB.Label LblProdutoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2400
               TabIndex        =   18
               Top             =   2190
               Width           =   5895
            End
            Begin VB.Label LblProduto 
               AutoSize        =   -1  'True
               Caption         =   "&Produto :"
               Height          =   210
               Left            =   330
               TabIndex        =   16
               Top             =   2190
               Width           =   645
            End
            Begin VB.Label LblCodigoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2400
               TabIndex        =   15
               Top             =   1830
               Width           =   5895
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código :"
               Height          =   210
               Left            =   330
               TabIndex        =   13
               Top             =   1830
               Width           =   585
            End
            Begin VB.Label LblIndOper 
               AutoSize        =   -1  'True
               Caption         =   "&Ind Oper :"
               Height          =   210
               Left            =   330
               TabIndex        =   9
               Top             =   1470
               Width           =   705
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   330
               TabIndex        =   7
               Top             =   1110
               Width           =   420
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1965
               TabIndex        =   6
               Top             =   750
               Width           =   5895
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   330
               TabIndex        =   4
               Top             =   750
               Width           =   720
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   330
               TabIndex        =   2
               Top             =   390
               Width           =   690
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":035E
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":0AB0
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":1202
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":1954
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":20A6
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
         Left            =   240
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
         Left            =   10710
         Top             =   5430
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
               Picture         =   "FrmLivsPedPisCofinsF100.frx":2640
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":295C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":2C78
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":2F94
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":3870
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":3B8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":3FE0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":4434
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivsPedPisCofinsF100.frx":4750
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
         Picture         =   "FrmLivsPedPisCofinsF100.frx":4A6A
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
Attribute VB_Name = "FrmLivsPedPisCofinsF100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsF100 As Recordset
Dim TblLivsPedPisCofinsF100Aux As Recordset
Dim Registro As String
Dim LucroPresumido As Boolean
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = "SELECT LucroPresumido FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MNull(TblCons("LucroPresumido")) <> "" Then
       LucroPresumido = True
    Else
       LucroPresumido = False
    End If
    Set TblCons = Nothing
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
Private Sub Ativa_Botao()
    TabNavegacao.Enabled = False
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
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
    TxtIndOper.Enabled = True
    TxtNatRec.Enabled = True
    TxtCodigo.Enabled = True
    TxtProduto.Enabled = True
    TxtVlrOper.Enabled = True
    TxtCstPis.Enabled = True
    TxtVlrBasePis.Enabled = True
    TxtAliqPis.Enabled = True
    TxtVlrPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtVlrBaseCofins.Enabled = True
    TxtAliqCofins.Enabled = True
    TxtVlrCofins.Enabled = True
    TxtNatBaseCred.Enabled = True
    TxtIndOrigCred.Enabled = True
    TxtConta.Enabled = True
    TxtContaContabil.Enabled = True
    TxtContaDescricao.Enabled = True
    TxtDescDocOper.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtIndOper.Enabled = False
    TxtNatRec.Enabled = False
    TxtCodigo.Enabled = False
    TxtProduto.Enabled = False
    TxtVlrOper.Enabled = False
    TxtCstPis.Enabled = False
    TxtVlrBasePis.Enabled = False
    TxtAliqPis.Enabled = False
    TxtVlrPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtVlrBaseCofins.Enabled = False
    TxtAliqCofins.Enabled = False
    TxtVlrCofins.Enabled = False
    TxtNatBaseCred.Enabled = False
    TxtIndOrigCred.Enabled = False
    TxtConta.Enabled = False
    TxtContaContabil.Enabled = False
    TxtContaDescricao.Enabled = False
    TxtDescDocOper.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsF100.EOF Or TblLivSpedPisCofinsF100.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivsPedPisCofinsF100 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsF100("Registro"))
    Set TblLivsPedPisCofinsF100Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Registro"))) Then TxtRegistro = Trim(TblLivsPedPisCofinsF100Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivsPedPisCofinsF100Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Data"))) Then TxtData = Trim(TblLivsPedPisCofinsF100Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("IndOper"))) Then TxtIndOper = Trim(TblLivsPedPisCofinsF100Aux("IndOper")) Else TxtIndOper = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("NatRec"))) Then TxtNatRec = Trim(TblLivsPedPisCofinsF100Aux("NatRec")) Else TxtNatRec = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Codigo"))) Then TxtCodigo = Trim(TblLivsPedPisCofinsF100Aux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Produto"))) Then TxtProduto = Trim(TblLivsPedPisCofinsF100Aux("Produto")) Else TxtProduto = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("VlrOper"))) Then TxtVlrOper = MFormat(TblLivsPedPisCofinsF100Aux("VlrOper"), "999999999999#,##")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("CstPis"))) Then TxtCstPis = Trim(TblLivsPedPisCofinsF100Aux("CstPis")) Else TxtCstPis = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("VlrBasePis"))) Then TxtVlrBasePis = MFormat(TblLivsPedPisCofinsF100Aux("VlrBasePis"), "999999999999#,##")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("AliqPis"))) Then TxtAliqPis = MFormat(TblLivsPedPisCofinsF100Aux("AliqPis"), "999#,####")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("VlrPis"))) Then TxtVlrPis = MFormat(TblLivsPedPisCofinsF100Aux("VlrPis"), "999999999999#,##")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("CstCofins"))) Then TxtCstCofins = Trim(TblLivsPedPisCofinsF100Aux("CstCofins")) Else TxtCstCofins = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("VlrBaseCofins"))) Then TxtVlrBaseCofins = MFormat(TblLivsPedPisCofinsF100Aux("VlrBaseCofins"), "999999999999#,##")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("AliqCofins"))) Then TxtAliqCofins = MFormat(TblLivsPedPisCofinsF100Aux("AliqCofins"), "999#,####")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("VlrCofins"))) Then TxtVlrCofins = MFormat(TblLivsPedPisCofinsF100Aux("VlrCofins"), "999999999999#,##")
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("NatBaseCred"))) Then TxtNatBaseCred = Trim(TblLivsPedPisCofinsF100Aux("NatBaseCred")) Else TxtNatBaseCred = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Indorigcred"))) Then TxtIndOrigCred = Trim(TblLivsPedPisCofinsF100Aux("Indorigcred")) Else TxtIndOrigCred = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("Conta"))) Then TxtConta = Trim(TblLivsPedPisCofinsF100Aux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("ContaContabil"))) Then TxtContaContabil = Trim(TblLivsPedPisCofinsF100Aux("ContaContabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("ContaDescricao"))) Then TxtContaDescricao = Trim(TblLivsPedPisCofinsF100Aux("ContaDescricao")) Else TxtContaDescricao = ""
    If Not (IsNull(TblLivsPedPisCofinsF100Aux("DescDocOper"))) Then TxtDescDocOper = Trim(TblLivsPedPisCofinsF100Aux("DescDocOper")) Else TxtDescDocOper = ""
    DescricaoEmpresa
    DescricaoCodigo
    DescricaoProduto
    DescricaoCstPis
    DescricaoCstCofins
    DescricaoNatBaseCred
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
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndOper": CpoTxt(NCpo) = TxtIndOper: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "NatRec": CpoTxt(NCpo) = TxtNatRec: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrOper": CpoTxt(NCpo) = TxtVlrOper: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBasePis": CpoTxt(NCpo) = TxtVlrBasePis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqPis": CpoTxt(NCpo) = TxtAliqPis: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrPis": CpoTxt(NCpo) = TxtVlrPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseCofins": CpoTxt(NCpo) = TxtVlrBaseCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqCofins": CpoTxt(NCpo) = TxtAliqCofins: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrCofins": CpoTxt(NCpo) = TxtVlrCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "NatBaseCred": CpoTxt(NCpo) = TxtNatBaseCred: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Indorigcred": CpoTxt(NCpo) = TxtIndOrigCred: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A19"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaContabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaDescricao": CpoTxt(NCpo) = TxtContaDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescDocOper": CpoTxt(NCpo) = TxtDescDocOper: CpoMas(NCpo) = "A100"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivsPedPisCofinsF100 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivsPedPisCofinsF100(" + Chr(13)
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
        SQL = "UPDATE LivsPedPisCofinsF100 SET " + Chr(13)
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
    TxtIndOper = ""
    TxtNatRec = ""
    TxtCodigo = ""
    TxtProduto = ""
    TxtVlrOper = ""
    TxtCstPis = ""
    TxtVlrBasePis = ""
    TxtAliqPis = ""
    TxtVlrPis = ""
    TxtCstCofins = ""
    TxtVlrBaseCofins = ""
    TxtAliqCofins = ""
    TxtVlrCofins = ""
    TxtNatBaseCred = ""
    TxtIndOrigCred = ""
    TxtConta = ""
    TxtContaContabil = ""
    TxtContaDescricao = ""
    TxtDescDocOper = ""
    LblEmpresaDescricao.Caption = ""
    LblCodigoDescricao.Caption = ""
    LblProdutoDescricao.Caption = ""
    LblCstPisDescricao.Caption = ""
    LblCstCofinsDescricao.Caption = ""
    LblNatBaseCredDescricao.Caption = ""
    LblContaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
        If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
        If TxtData = "" Then TxtData.SetFocus: Exit Sub
        If TxtIndOper = "" Then TxtIndOper.SetFocus: Exit Sub
        'If TxtNatRec  = "" Then TxtNatRec.SetFocus : Exit Sub
        'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
        If TxtProduto = "" Then TxtProduto.SetFocus: Exit Sub
        If TxtVlrOper = "" Then TxtVlrOper.SetFocus: Exit Sub
        If TxtCstPis = "" Then TxtCstPis.SetFocus: Exit Sub
        'If TxtVlrBasePis  = "" Then TxtVlrBasePis.SetFocus : Exit Sub
        'If TxtAliqPis  = "" Then TxtAliqPis.SetFocus : Exit Sub
        'If TxtVlrPis  = "" Then TxtVlrPis.SetFocus : Exit Sub
        If TxtCstCofins = "" Then TxtCstCofins.SetFocus: Exit Sub
        'If TxtVlrBaseCofins  = "" Then TxtVlrBaseCofins.SetFocus : Exit Sub
        'If TxtAliqCofins  = "" Then TxtAliqCofins.SetFocus : Exit Sub
        'If TxtVlrCofins  = "" Then TxtVlrCofins.SetFocus : Exit Sub
        'If TxtNatBaseCred  = "" Then TxtNatBaseCred.SetFocus : Exit Sub
        'If TxtIndorigcred  = "" Then TxtIndorigcred.SetFocus : Exit Sub
         If TxtConta = "" Then TabNavegacao.Tab = 2: TxtConta.SetFocus: Exit Sub
        If TxtContaContabil <> "" And TxtContaDescricao = "" Then TabNavegacao.Tab = 2: TxtContaDescricao.SetFocus: Exit Sub
        If TxtContaDescricao <> "" And TxtContaContabil = "" Then TabNavegacao.Tab = 2: TxtContaContabil.SetFocus: Exit Sub
        'If TxtDescDocOper  = "" Then TxtDescDocOper.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        TxtVlrBasePis = PFormat(TxtVlrOper, "999999999999#,##")
        TxtVlrBaseCofins = PFormat(TxtVlrOper, "999999999999#,##")
        TxtVlrPis = MFormat(MVal(TxtVlrBasePis) * MVal(TxtAliqPis) / 100, "999999999999#,##")
        TxtVlrCofins = MFormat(MVal(TxtVlrBaseCofins) * MVal(TxtAliqCofins) / 100, "999999999999#,##")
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
        '----------------------------------------------------------------------------------------------------
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
        AbreTabela.SqlSELECT (SQL)
        '----------------------------------------------------------------------------------------------------
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + MSqlStr("PERIODO : " + Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY") + " A " + Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")) + " AS Periodo" + Chr(13)
        SQL = SQL + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
        '----------------------------------------------------------------------------------------------------
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivsPedPisCofinsF100Rel"
        AbreTabela.SqlSELECT (SQL)
        '----------------------------------------------------------------------------------------------------
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivsPedPisCofinsF100Rel AS" + Chr(13)
        SQL = SQL + " SELECT * FROM LivSpedPisCofinsF100" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '----------------------------------------------------------------------------------------------------
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsF100.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de LivsPedPisCofinsF100"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivsPedPisCofinsF100.Show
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
            SQL = "SELECT Registro FROM CadLivsPedPisCofinsF100 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsF100 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsF100.EOF) Then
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
    TblLivSpedPisCofinsF100.MoveFirst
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
    If TblLivSpedPisCofinsF100.BOF Then Exit Sub
    TblLivSpedPisCofinsF100.MovePrevious
    If TblLivSpedPisCofinsF100.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsF100.EOF Then Exit Sub
    TblLivSpedPisCofinsF100.MoveNext
    If TblLivSpedPisCofinsF100.EOF Then Exit Sub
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
    TblLivSpedPisCofinsF100.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsF100.AbsolutePosition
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
    TblLivSpedPisCofinsF100.MoveFirst
    TblLivSpedPisCofinsF100.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivsPedPisCofinsF100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivsPedPisCofinsF100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsF100 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF100.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivsPedPisCofinsF100"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivsPedPisCofinsF100"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsF100 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF100.MoveFirst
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
        SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsF100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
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
        FrmGridLivsPedPisCofinsF100.Show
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
    SQL = "SELECT Registro FROM LivsPedPisCofinsF100 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsF100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsF100.EOF) Then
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
Private Sub TxtIndOper_GotFocus()
    TxtIndOper.SelStart = 0
    TxtIndOper.SelLength = Len(TxtIndOper)
    TxtIndOper.BackColor = &H80000016
End Sub
Private Sub TxtIndOper_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndOper_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("2") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndOper_LostFocus()
    TxtIndOper.BackColor = &H80000005
End Sub
Private Sub TxtNatRec_GotFocus()
    TxtNatRec.SelStart = 0
    TxtNatRec.SelLength = Len(TxtNatRec)
    TxtNatRec.BackColor = &H80000016
End Sub
Private Sub TxtNatRec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNatRec_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNatRec_LostFocus()
    TxtNatRec.BackColor = &H80000005
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridCadFornecedor.Show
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodigo) <> 0 Then
        CodSuperus = TxtCodigo
        TxtCodigo = MFormat(TxtCodigo, "#####-#")
        SQL = "SELECT Codigo FROM CodPessoas"
        SQL = SQL + " WHERE Pessoas = " + MSqlNum(CodSuperus)
        SQL = SQL + " AND   Tipo = 'FOR'"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtCodigo = TblCons("Codigo")
        End If
        Set TblCons = Nothing
        DescricaoCodigo
    End If
End Sub
Private Sub DescricaoCodigo()
    If TxtCodigo = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor"
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodigoDescricao.Caption = TblCons("Nome")
    Else
        LblCodigoDescricao.Caption = ""
        If TxtCodigo <> "" Then
            MsgBox "Codigo Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo = ""
            TxtCodigo.SetFocus
        End If
    End If
    Set TblCons = Nothing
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
        FGrid = True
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProduto) <> 0 Then
        TxtProduto = MFormat(TxtProduto, "#####-#")
        DescricaoProduto
    End If
End Sub
Private Sub DescricaoProduto()
    If TxtProduto = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProduto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProdutoDescricao.Caption = TblCons("Nome")
    Else
        LblProdutoDescricao.Caption = ""
        If TxtProduto <> "" Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtProduto = ""
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlrOper_GotFocus()
    TxtVlrOper.SelStart = 0
    TxtVlrOper.SelLength = Len(TxtVlrOper)
    TxtVlrOper.BackColor = &H80000016
End Sub
Private Sub TxtVlrOper_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrOper_KeyPress(KeyAscii As Integer)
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
        TabNavegacao.Tab = 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrOper_LostFocus()
    TxtVlrOper.BackColor = &H80000005
    If Len(TxtVlrOper) <> 0 Then
        TxtVlrOper = MFormat(TxtVlrOper, "999999999999#,##")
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
    On Error Resume Next
    SQL = "SELECT * FROM LivStributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstPisDescricao.Caption = TblCons("Descricao")
        If Not (TxtCstPis = "01" Or TxtCstPis = "02" Or TxtCstPis = "50" Or TxtCstPis = "53") Then
            MsgBox "CstPis Válidos 01,02,50,53", vbExclamation, "Atenção"
            TxtCstPis = ""
            TxtCstPis.SetFocus
        End If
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
    TxtVlrBasePis = TxtVlrOper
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
    End If
End Sub
Private Sub TxtAliqPis_GotFocus()
    If TxtAliqPis = "" Then
       If TxtCstPis = "01" And LucroPresumido = False Then TxtAliqPis = "1,6500"
       If TxtCstPis = "01" And LucroPresumido = True Then TxtAliqPis = "0,6500"
       If TxtCstPis = "02" And LucroPresumido = False Then TxtAliqPis = "0,6500"
       If TxtCstPis = "02" And LucroPresumido = True Then TxtAliqPis = "0,6500"
       If TxtCstPis = "50" And LucroPresumido = False Then TxtAliqPis = "1,6500"
       If TxtCstPis = "50" And LucroPresumido = True Then TxtAliqPis = "0,0000"
       If TxtCstPis = "53" And LucroPresumido = False Then TxtAliqPis = "1,6500"
       If TxtCstPis = "53" And LucroPresumido = True Then TxtAliqPis = "0,0000"
    End If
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
        Okk = False
        If TxtCstPis = "01" And LucroPresumido = False And MVal(TxtAliqPis) <> 1.65 Then Okk = True
        If TxtCstPis = "01" And LucroPresumido = True And MVal(TxtAliqPis) <> 0.65 Then Okk = True
        If TxtCstPis = "02" And LucroPresumido = False And MVal(TxtAliqPis) <> 0.65 Then Okk = True
        If TxtCstPis = "02" And LucroPresumido = True And MVal(TxtAliqPis) <> 0.65 Then Okk = True
        If TxtCstPis = "50" And LucroPresumido = False And MVal(TxtAliqPis) <> 1.65 Then Okk = True
        If TxtCstPis = "50" And LucroPresumido = True And MVal(TxtAliqPis) <> 0 Then Okk = True
        If TxtCstPis = "53" And LucroPresumido = False And MVal(TxtAliqPis) <> 1.65 Then Okk = True
        If TxtCstPis = "53" And LucroPresumido = True And MVal(TxtAliqPis) <> 0 Then Okk = True
        If Okk = True Then MsgBox "Aliquota Incoerente com Cst", vbExclamation, "Atenção"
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
    If TxtCstCofins = "" Then TxtCstCofins = TxtCstPis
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
    On Error Resume Next
    SQL = "SELECT * FROM LivStributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstCofinsDescricao.Caption = TblCons("Descricao")
        If Not (TxtCstCofins = "01" Or TxtCstCofins = "02" Or TxtCstCofins = "50" Or TxtCstCofins = "53") Then
            MsgBox "CstCofins Válidos 01,02,50,53", vbExclamation, "Atenção"
            TxtCstCofins = ""
            TxtCstCofins.SetFocus
        End If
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
    TxtVlrBaseCofins = TxtVlrOper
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
    End If
End Sub
Private Sub TxtAliqCofins_GotFocus()
    If TxtAliqCofins = "" Then
       If TxtCstCofins = "01" And LucroPresumido = False Then TxtAliqCofins = "7,6000"
       If TxtCstCofins = "01" And LucroPresumido = True Then TxtAliqCofins = "3,0000"
       If TxtCstCofins = "02" And LucroPresumido = False Then TxtAliqCofins = "4,0000"
       If TxtCstCofins = "02" And LucroPresumido = True Then TxtAliqCofins = "4,0000"
       If TxtCstCofins = "50" And LucroPresumido = False Then TxtAliqCofins = "7,6000"
       If TxtCstCofins = "50" And LucroPresumido = True Then TxtAliqCofins = "0,0000"
       If TxtCstCofins = "53" And LucroPresumido = False Then TxtAliqCofins = "7,6000"
       If TxtCstCofins = "53" And LucroPresumido = True Then TxtAliqCofins = "0,0000"
    End If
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
        If TxtCstCofins = "01" And LucroPresumido = False And MVal(TxtAliqCofins) <> 7.6 Then Okk = True
        If TxtCstCofins = "01" And LucroPresumido = True And MVal(TxtAliqCofins) <> 3 Then Okk = True
        If TxtCstCofins = "02" And LucroPresumido = False And MVal(TxtAliqCofins) <> 4 Then Okk = True
        If TxtCstCofins = "02" And LucroPresumido = True And MVal(TxtAliqCofins) <> 4 Then Okk = True
        If TxtCstCofins = "50" And LucroPresumido = False And MVal(TxtAliqCofins) <> 7.6 Then Okk = True
        If TxtCstCofins = "50" And LucroPresumido = True And MVal(TxtAliqCofins) <> 0 Then Okk = True
        If TxtCstCofins = "53" And LucroPresumido = False And MVal(TxtAliqCofins) <> 7.6 Then Okk = True
        If TxtCstCofins = "53" And LucroPresumido = True And MVal(TxtAliqCofins) <> 0 Then Okk = True
        If Okk = True Then MsgBox "Aliquota Incoerente com Cst", vbExclamation, "Atenção"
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
Private Sub TxtNatBaseCred_GotFocus()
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
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: Sendkeys "+{TAB}"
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
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("1") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndOrigCred_LostFocus()
    TxtIndOrigCred.BackColor = &H80000005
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao_LostFocus()
    TxtContaDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtDescDocOper_GotFocus()
    TxtDescDocOper.SelStart = 0
    TxtDescDocOper.SelLength = Len(TxtDescDocOper)
    TxtDescDocOper.BackColor = &H80000016
End Sub
Private Sub TxtDescDocOper_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescDocOper_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescDocOper_LostFocus()
    TxtDescDocOper.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
