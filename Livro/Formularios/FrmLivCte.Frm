VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivCte 
   Caption         =   "Cadastro de Conhecimentos de Transportes Eletrônicos"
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
   Icon            =   "FrmLivCte.frx":0000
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
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6480
         MaxLength       =   3
         TabIndex        =   4
         Top             =   200
         Width           =   570
      End
      Begin VB.TextBox TxtParticipante 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   8
         TabIndex        =   69
         Top             =   4730
         Width           =   960
      End
      Begin VB.TextBox TxtCstIcms 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7875
         MaxLength       =   3
         TabIndex        =   41
         ToolTipText     =   "00-Documento Regular"
         Top             =   2170
         Width           =   500
      End
      Begin VB.TextBox TxtReducao 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1550
         MaxLength       =   16
         TabIndex        =   37
         Top             =   2170
         Width           =   1700
      End
      Begin VB.TextBox TxtCstPisCofins 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   2
         TabIndex        =   52
         ToolTipText     =   "00-Documento Regular"
         Top             =   3130
         Width           =   420
      End
      Begin VB.TextBox TxtValorCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6680
         MaxLength       =   16
         TabIndex        =   56
         Top             =   3130
         Width           =   1700
      End
      Begin VB.TextBox TxtAliquotaCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4550
         MaxLength       =   16
         TabIndex        =   54
         Top             =   3130
         Width           =   900
      End
      Begin VB.TextBox TxtValorPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6680
         MaxLength       =   16
         TabIndex        =   50
         Top             =   2810
         Width           =   1700
      End
      Begin VB.TextBox TxtBasePisCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1550
         MaxLength       =   16
         TabIndex        =   46
         Top             =   2810
         Width           =   1700
      End
      Begin VB.TextBox TxtAliquotaPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4550
         MaxLength       =   16
         TabIndex        =   48
         Top             =   2810
         Width           =   900
      End
      Begin VB.TextBox TxtProduto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   8
         TabIndex        =   66
         Top             =   4410
         Width           =   960
      End
      Begin VB.TextBox TxtAliquotaIcms 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4550
         MaxLength       =   16
         TabIndex        =   33
         Top             =   1850
         Width           =   900
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   10
         TabIndex        =   2
         Top             =   200
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3570
         MaxLength       =   2
         TabIndex        =   84
         Top             =   200
         Width           =   420
      End
      Begin VB.TextBox TxtOperacao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         Locked          =   -1  'True
         MaxLength       =   1
         TabIndex        =   7
         ToolTipText     =   "0-Aquisição/1-Prestação"
         Top             =   570
         Width           =   250
      End
      Begin VB.TextBox TxtPropTerc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3200
         MaxLength       =   1
         TabIndex        =   9
         ToolTipText     =   "0-Emissão Própria/1-Terceiros"
         Top             =   570
         Width           =   250
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5000
         MaxLength       =   1
         TabIndex        =   11
         ToolTipText     =   "0-CE/1-BP"
         Top             =   570
         Width           =   250
      End
      Begin VB.TextBox TxtPorConta 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7600
         MaxLength       =   1
         TabIndex        =   13
         ToolTipText     =   "0-Por Conta de Terceiros/1-Por Conta do Emitente/2-Por Conta do Destinatário/9-Sem Cobrança de Frete"
         Top             =   570
         Width           =   250
      End
      Begin VB.TextBox TxtModelo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   2
         TabIndex        =   15
         Top             =   890
         Width           =   420
      End
      Begin VB.TextBox TxtSituacao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3050
         MaxLength       =   2
         TabIndex        =   17
         ToolTipText     =   "00-Documento Regular"
         Top             =   890
         Width           =   420
      End
      Begin VB.TextBox TxtSerie 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4830
         MaxLength       =   2
         TabIndex        =   19
         Top             =   890
         Width           =   420
      End
      Begin VB.TextBox TxtDocumento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6780
         MaxLength       =   9
         TabIndex        =   21
         Top             =   890
         Width           =   1080
      End
      Begin VB.TextBox TxtChave 
         Height          =   315
         Left            =   1550
         MaxLength       =   44
         TabIndex        =   58
         Top             =   3450
         Width           =   5280
      End
      Begin VB.TextBox TxtEmissao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   10
         TabIndex        =   23
         Top             =   1210
         Width           =   1200
      End
      Begin VB.TextBox TxtAquisicao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6670
         MaxLength       =   10
         TabIndex        =   25
         Top             =   1210
         Width           =   1200
      End
      Begin VB.TextBox TxtTotal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1550
         MaxLength       =   16
         TabIndex        =   27
         Top             =   1530
         Width           =   1700
      End
      Begin VB.TextBox TxtDesconto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6680
         MaxLength       =   16
         TabIndex        =   29
         Top             =   1530
         Width           =   1700
      End
      Begin VB.TextBox TxtCfop 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   4
         TabIndex        =   43
         Top             =   2490
         Width           =   480
      End
      Begin VB.TextBox TxtBaseIcms 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1550
         MaxLength       =   16
         TabIndex        =   31
         Top             =   1850
         Width           =   1700
      End
      Begin VB.TextBox TxtValorIcms 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6680
         MaxLength       =   16
         TabIndex        =   35
         Top             =   1850
         Width           =   1700
      End
      Begin VB.TextBox TxtNTributado 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4875
         MaxLength       =   16
         TabIndex        =   39
         Top             =   2170
         Width           =   1700
      End
      Begin VB.TextBox TxtMunicipioOrigem 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   8
         TabIndex        =   60
         Top             =   3770
         Width           =   960
      End
      Begin VB.TextBox TxtMunicipioDestino 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1550
         MaxLength       =   8
         TabIndex        =   63
         Top             =   4090
         Width           =   960
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   73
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
         TabIndex        =   74
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCte.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   75
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCte.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   76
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
         TabIndex        =   77
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCte.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   78
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCte.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   79
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCte.frx":2612
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   80
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   81
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   5610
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
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   0
         Top             =   5460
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
               Picture         =   "FrmLivCte.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCte.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   71
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCte.frx":4FD6
      End
      Begin VB.Label LblTipoMovimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7050
         TabIndex        =   5
         Top             =   200
         Width           =   3600
      End
      Begin VB.Label LblTipoMovimento 
         AutoSize        =   -1  'True
         Caption         =   "&TpMov:"
         Height          =   210
         Left            =   5820
         TabIndex        =   3
         Top             =   200
         Width           =   525
      End
      Begin VB.Label LblParticipante 
         AutoSize        =   -1  'True
         Caption         =   "&Participante :"
         Height          =   210
         Left            =   150
         TabIndex        =   68
         Top             =   4725
         Width           =   930
      End
      Begin VB.Label LblParticipanteDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2505
         TabIndex        =   70
         Top             =   4730
         Width           =   5895
      End
      Begin VB.Label LblCstIcms 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Icms :"
         Height          =   210
         Left            =   6900
         TabIndex        =   40
         Top             =   2170
         Width           =   705
      End
      Begin VB.Label LblReducao 
         AutoSize        =   -1  'True
         Caption         =   "&Redução BaseCalc:"
         Height          =   210
         Left            =   150
         TabIndex        =   36
         Top             =   2175
         Width           =   1425
      End
      Begin VB.Label LblCstPisCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Pis/Cofins:"
         Height          =   210
         Left            =   150
         TabIndex        =   51
         Top             =   3130
         Width           =   1050
      End
      Begin VB.Label LblValorCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Cofins :"
         Height          =   210
         Left            =   5500
         TabIndex        =   55
         Top             =   3130
         Width           =   990
      End
      Begin VB.Label LblAliquotaCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Aliquota Cofins :"
         Height          =   210
         Left            =   3300
         TabIndex        =   53
         Top             =   3130
         Width           =   1185
      End
      Begin VB.Label LblValorPis 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Pis :"
         Height          =   210
         Left            =   5500
         TabIndex        =   49
         Top             =   2810
         Width           =   735
      End
      Begin VB.Label LblBasePisCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Base Pis/Cofins :"
         Height          =   210
         Left            =   150
         TabIndex        =   45
         Top             =   2810
         Width           =   1230
      End
      Begin VB.Label LblAliquotaPis 
         AutoSize        =   -1  'True
         Caption         =   "&Aliquota Pis :"
         Height          =   210
         Left            =   3300
         TabIndex        =   47
         Top             =   2810
         Width           =   930
      End
      Begin VB.Label LblProdutoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2505
         TabIndex        =   67
         Top             =   4410
         Width           =   5895
      End
      Begin VB.Label LblProduto 
         AutoSize        =   -1  'True
         Caption         =   "&Produto:"
         Height          =   210
         Left            =   150
         TabIndex        =   65
         Top             =   4410
         Width           =   600
      End
      Begin VB.Label LblAliquotaIcms 
         AutoSize        =   -1  'True
         Caption         =   "&Aliquota :"
         Height          =   210
         Left            =   3750
         TabIndex        =   32
         Top             =   1850
         Width           =   675
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   1575
         Left            =   9000
         Picture         =   "FrmLivCte.frx":58B0
         Stretch         =   -1  'True
         Top             =   900
         Width           =   1635
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   200
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   2800
         TabIndex        =   83
         Top             =   200
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4005
         TabIndex        =   85
         Top             =   200
         Width           =   1665
      End
      Begin VB.Label LblOperacao 
         AutoSize        =   -1  'True
         Caption         =   "&Operação :"
         Height          =   210
         Left            =   150
         TabIndex        =   6
         Top             =   570
         Width           =   810
      End
      Begin VB.Label LblPropTerc 
         AutoSize        =   -1  'True
         Caption         =   "&Prop/Terc :"
         Height          =   210
         Left            =   2200
         TabIndex        =   8
         Top             =   570
         Width           =   795
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo :"
         Height          =   210
         Left            =   4200
         TabIndex        =   10
         Top             =   570
         Width           =   390
      End
      Begin VB.Label LblPorConta 
         AutoSize        =   -1  'True
         Caption         =   "&Por Conta :"
         Height          =   210
         Left            =   6600
         TabIndex        =   12
         Top             =   570
         Width           =   795
      End
      Begin VB.Label LblModelo 
         AutoSize        =   -1  'True
         Caption         =   "&Modelo :"
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   890
         Width           =   600
      End
      Begin VB.Label LblSituacao 
         AutoSize        =   -1  'True
         Caption         =   "&Situação:"
         Height          =   210
         Left            =   2200
         TabIndex        =   16
         Top             =   890
         Width           =   675
      End
      Begin VB.Label LblSerie 
         AutoSize        =   -1  'True
         Caption         =   "&Série :"
         Height          =   210
         Left            =   4200
         TabIndex        =   18
         Top             =   890
         Width           =   465
      End
      Begin VB.Label LblDocumento 
         AutoSize        =   -1  'True
         Caption         =   "&Documento :"
         Height          =   210
         Left            =   5500
         TabIndex        =   20
         Top             =   890
         Width           =   900
      End
      Begin VB.Label LblChave 
         AutoSize        =   -1  'True
         Caption         =   "&Chave :"
         Height          =   210
         Left            =   150
         TabIndex        =   57
         Top             =   3450
         Width           =   555
      End
      Begin VB.Label LblEmissao 
         AutoSize        =   -1  'True
         Caption         =   "&Emissão :"
         Height          =   210
         Left            =   150
         TabIndex        =   22
         Top             =   1210
         Width           =   690
      End
      Begin VB.Label LblAquisicao 
         AutoSize        =   -1  'True
         Caption         =   "&Aquisição :"
         Height          =   210
         Left            =   5500
         TabIndex        =   24
         Top             =   1210
         Width           =   810
      End
      Begin VB.Label LblTotal 
         AutoSize        =   -1  'True
         Caption         =   "&Total :"
         Height          =   210
         Left            =   150
         TabIndex        =   26
         Top             =   1530
         Width           =   435
      End
      Begin VB.Label LblDesconto 
         AutoSize        =   -1  'True
         Caption         =   "&Desconto :"
         Height          =   210
         Left            =   5500
         TabIndex        =   28
         Top             =   1530
         Width           =   780
      End
      Begin VB.Label LblCfop 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop :"
         Height          =   210
         Left            =   150
         TabIndex        =   42
         Top             =   2490
         Width           =   435
      End
      Begin VB.Label LblCfopDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2030
         TabIndex        =   44
         Top             =   2490
         Width           =   6350
      End
      Begin VB.Label LblBaseIcms 
         AutoSize        =   -1  'True
         Caption         =   "&Base Icms :"
         Height          =   210
         Left            =   150
         TabIndex        =   30
         Top             =   1850
         Width           =   840
      End
      Begin VB.Label LblValorIcms 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Icms :"
         Height          =   210
         Left            =   5500
         TabIndex        =   34
         Top             =   1850
         Width           =   855
      End
      Begin VB.Label LblNtributado 
         AutoSize        =   -1  'True
         Caption         =   "&Não Tributado :"
         Height          =   210
         Left            =   3705
         TabIndex        =   38
         Top             =   2170
         Width           =   1095
      End
      Begin VB.Label LblMunicipioOrigem 
         AutoSize        =   -1  'True
         Caption         =   "&Municipio Origem :"
         Height          =   210
         Left            =   150
         TabIndex        =   59
         Top             =   3770
         Width           =   1305
      End
      Begin VB.Label LblMunicipioOrigemDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2505
         TabIndex        =   61
         Top             =   3770
         Width           =   5895
      End
      Begin VB.Label LblMunicipioDestino 
         AutoSize        =   -1  'True
         Caption         =   "&Municipio Destino :"
         Height          =   210
         Left            =   150
         TabIndex        =   62
         Top             =   4090
         Width           =   1335
      End
      Begin VB.Label LblMunicipioDestinoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2505
         TabIndex        =   64
         Top             =   4090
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
         TabIndex        =   72
         Top             =   5640
         Width           =   11010
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   82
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
Attribute VB_Name = "FrmLivCte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivCte As Recordset
Dim TblLivCteAux As Recordset
Dim Registro As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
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
    TxtOperacao.Enabled = True
    TxtPropTerc.Enabled = True
    TxtTipo.Enabled = True
    TxtPorConta.Enabled = True
    TxtModelo.Enabled = True
    TxtSituacao.Enabled = True
    TxtSerie.Enabled = True
    TxtDocumento.Enabled = True
    TxtChave.Enabled = True
    TxtEmissao.Enabled = True
    TxtAquisicao.Enabled = True
    TxtTotal.Enabled = True
    TxtDesconto.Enabled = True
    TxtCfop.Enabled = True
    TxtTipoMovimento.Enabled = True
    TxtCstIcms.Enabled = True
    TxtBaseIcms.Enabled = True
    TxtAliquotaIcms.Enabled = True
    TxtValorIcms.Enabled = True
    TxtReducao.Enabled = True
    TxtNTributado.Enabled = True
    TxtCstPisCofins.Enabled = True
    TxtBasePisCofins.Enabled = True
    TxtAliquotaPis.Enabled = True
    TxtValorPis.Enabled = True
    TxtAliquotaCofins.Enabled = True
    TxtValorCofins.Enabled = True
    TxtMunicipioOrigem.Enabled = True
    TxtMunicipioDestino.Enabled = True
    TxtProduto.Enabled = True
    TxtParticipante.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtOperacao.Enabled = False
    TxtPropTerc.Enabled = False
    TxtTipo.Enabled = False
    TxtPorConta.Enabled = False
    TxtModelo.Enabled = False
    TxtSituacao.Enabled = False
    TxtSerie.Enabled = False
    TxtDocumento.Enabled = False
    TxtChave.Enabled = False
    TxtEmissao.Enabled = False
    TxtAquisicao.Enabled = False
    TxtTotal.Enabled = False
    TxtDesconto.Enabled = False
    TxtCfop.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtCstIcms.Enabled = False
    TxtBaseIcms.Enabled = False
    TxtAliquotaIcms.Enabled = False
    TxtValorIcms.Enabled = False
    TxtReducao.Enabled = False
    TxtNTributado.Enabled = False
    TxtCstPisCofins.Enabled = False
    TxtBasePisCofins.Enabled = False
    TxtAliquotaPis.Enabled = False
    TxtValorPis.Enabled = False
    TxtAliquotaCofins.Enabled = False
    TxtValorCofins.Enabled = False
    TxtMunicipioOrigem.Enabled = False
    TxtMunicipioDestino.Enabled = False
    TxtProduto.Enabled = False
    TxtParticipante.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivCte.EOF Or TblLivCte.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivCte WHERE Registro = " + MSqlStr(TblLivCte("Registro"))
    Set TblLivCteAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivCteAux("Registro"))) Then TxtRegistro = Trim(TblLivCteAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivCteAux("Empresa"))) Then TxtEmpresa = Trim(TblLivCteAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivCteAux("Operacao"))) Then TxtOperacao = Trim(TblLivCteAux("Operacao")) Else TxtOperacao = ""
    If Not (IsNull(TblLivCteAux("PropTerc"))) Then TxtPropTerc = Trim(TblLivCteAux("PropTerc")) Else TxtPropTerc = ""
    If Not (IsNull(TblLivCteAux("Tipo"))) Then TxtTipo = Trim(TblLivCteAux("Tipo")) Else TxtTipo = ""
    If Not (IsNull(TblLivCteAux("PorConta"))) Then TxtPorConta = Trim(TblLivCteAux("PorConta")) Else TxtPorConta = ""
    If Not (IsNull(TblLivCteAux("Modelo"))) Then TxtModelo = Trim(TblLivCteAux("Modelo")) Else TxtModelo = ""
    If Not (IsNull(TblLivCteAux("Situacao"))) Then TxtSituacao = Trim(TblLivCteAux("Situacao")) Else TxtSituacao = ""
    If Not (IsNull(TblLivCteAux("Serie"))) Then TxtSerie = Trim(TblLivCteAux("Serie")) Else TxtSerie = ""
    If Not (IsNull(TblLivCteAux("Documento"))) Then TxtDocumento = Trim(TblLivCteAux("Documento")) Else TxtDocumento = ""
    If Not (IsNull(TblLivCteAux("Chave"))) Then TxtChave = Trim(TblLivCteAux("Chave")) Else TxtChave = ""
    If Not (IsNull(TblLivCteAux("Emissao"))) Then TxtEmissao = Trim(TblLivCteAux("Emissao")) Else TxtEmissao = ""
    If Not (IsNull(TblLivCteAux("Aquisicao"))) Then TxtAquisicao = Trim(TblLivCteAux("Aquisicao")) Else TxtAquisicao = ""
    If Not (IsNull(TblLivCteAux("Total"))) Then TxtTotal = MFormat(TblLivCteAux("Total"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("Desconto"))) Then TxtDesconto = MFormat(TblLivCteAux("Desconto"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("Cfop"))) Then TxtCfop = Trim(TblLivCteAux("Cfop")) Else TxtCfop = ""
    If Not (IsNull(TblLivCteAux("TipoMovimento"))) Then TxtTipoMovimento = Trim(TblLivCteAux("TipoMovimento")) Else TxtTipoMovimento = ""
    If Not (IsNull(TblLivCteAux("CstIcms"))) Then TxtCstIcms = Trim(TblLivCteAux("CstIcms")) Else TxtCstIcms = ""
    If Not (IsNull(TblLivCteAux("BaseIcms"))) Then TxtBaseIcms = MFormat(TblLivCteAux("BaseIcms"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("AliquotaIcms"))) Then TxtAliquotaIcms = MFormat(TblLivCteAux("AliquotaIcms"), "99#,##")
    If Not (IsNull(TblLivCteAux("ValorIcms"))) Then TxtValorIcms = MFormat(TblLivCteAux("ValorIcms"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("Reducao"))) Then TxtReducao = MFormat(TblLivCteAux("Reducao"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("NTributado"))) Then TxtNTributado = MFormat(TblLivCteAux("NTributado"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("CstPisCofins"))) Then TxtCstPisCofins = Trim(TblLivCteAux("CstPisCofins")) Else TxtCstPisCofins = ""
    If Not (IsNull(TblLivCteAux("BasePisCofins"))) Then TxtBasePisCofins = MFormat(TblLivCteAux("BasePisCofins"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("AliquotaPis"))) Then TxtAliquotaPis = MFormat(TblLivCteAux("AliquotaPis"), "99#,##")
    If Not (IsNull(TblLivCteAux("ValorPis"))) Then TxtValorPis = MFormat(TblLivCteAux("ValorPis"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("AliquotaCofins"))) Then TxtAliquotaCofins = MFormat(TblLivCteAux("AliquotaCofins"), "99#,##")
    If Not (IsNull(TblLivCteAux("ValorCofins"))) Then TxtValorCofins = MFormat(TblLivCteAux("ValorCofins"), "999999999999#,##")
    If Not (IsNull(TblLivCteAux("MunicipioOrigem"))) Then TxtMunicipioOrigem = Trim(TblLivCteAux("MunicipioOrigem")) Else TxtMunicipioOrigem = ""
    If Not (IsNull(TblLivCteAux("MunicipioDestino"))) Then TxtMunicipioDestino = Trim(TblLivCteAux("MunicipioDestino")) Else TxtMunicipioDestino = ""
    If Not (IsNull(TblLivCteAux("Produto"))) Then TxtProduto = Trim(TblLivCteAux("Produto")) Else TxtProduto = ""
    If Not (IsNull(TblLivCteAux("Participante"))) Then TxtParticipante = Trim(TblLivCteAux("Participante")) Else TxtParticipante = ""
    DescricaoEmpresa
    DescricaoCfop
    DescricaoTipoMovimento
    DescricaoMunicipioOrigem
    DescricaoMunicipioDestino
    DescricaoProduto
    DescricaoParticipante
    Registro = TxtRegistro
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + "     Documento : " + TxtDocumento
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Operacao": CpoTxt(NCpo) = TxtOperacao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "PropTerc": CpoTxt(NCpo) = TxtPropTerc: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "PorConta": CpoTxt(NCpo) = TxtPorConta: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Modelo": CpoTxt(NCpo) = TxtModelo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Situacao": CpoTxt(NCpo) = TxtSituacao: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = TxtSerie: CpoMas(NCpo) = "9#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "999######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Chave": CpoTxt(NCpo) = TxtChave: CpoMas(NCpo) = "A44"
    NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = TxtEmissao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Aquisicao": CpoTxt(NCpo) = TxtAquisicao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Total": CpoTxt(NCpo) = TxtTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstIcms": CpoTxt(NCpo) = TxtCstIcms: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = TxtBaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliquotaIcms": CpoTxt(NCpo) = TxtAliquotaIcms: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorIcms": CpoTxt(NCpo) = TxtValorIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Reducao": CpoTxt(NCpo) = TxtReducao: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "NTributado": CpoTxt(NCpo) = TxtNTributado: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPisCofins": CpoTxt(NCpo) = TxtCstPisCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BasePisCofins": CpoTxt(NCpo) = TxtBasePisCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliquotaPis": CpoTxt(NCpo) = TxtAliquotaPis: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = TxtValorPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliquotaCofins": CpoTxt(NCpo) = TxtAliquotaCofins: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = TxtValorCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "MunicipioOrigem": CpoTxt(NCpo) = TxtMunicipioOrigem: CpoMas(NCpo) = "##-#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "MunicipioDestino": CpoTxt(NCpo) = TxtMunicipioDestino: CpoMas(NCpo) = "##-#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Participante": CpoTxt(NCpo) = TxtParticipante: CpoMas(NCpo) = "#####-#"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivCte WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivCte(" + Chr(13)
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
        SQL = "UPDATE LivCte SET " + Chr(13)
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
    On Error GoTo 0
    Screen.MousePointer = 0
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
    Else
        Ms = Err.Description
        MsgBox Ms, vbCritical, "Atenção!"
    End If
    '****************************************************************************************************************************
    Arquivo.RollbackTrans
    '****************************************************************************************************************************
    Exit Sub
ExitSub:
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtOperacao = ""
    TxtPropTerc = ""
    TxtTipo = ""
    TxtPorConta = ""
    TxtModelo = ""
    TxtSituacao = ""
    TxtSerie = ""
    TxtDocumento = ""
    TxtChave = ""
    TxtEmissao = ""
    TxtAquisicao = ""
    TxtTotal = ""
    TxtDesconto = ""
    TxtCfop = ""
    TxtTipoMovimento = ""
    TxtCstIcms = ""
    TxtBaseIcms = ""
    TxtAliquotaIcms = ""
    TxtValorIcms = ""
    TxtReducao = ""
    TxtNTributado = ""
    TxtCstPisCofins = ""
    TxtBasePisCofins = ""
    TxtAliquotaPis = ""
    TxtValorPis = ""
    TxtAliquotaCofins = ""
    TxtValorCofins = ""
    TxtMunicipioOrigem = ""
    TxtMunicipioDestino = ""
    TxtProduto = ""
    TxtParticipante = ""
    LblEmpresaDescricao.Caption = ""
    LblCfopDescricao.Caption = ""
    LblTipoMovimentoDescricao.Caption = ""
    LblMunicipioOrigemDescricao.Caption = ""
    LblMunicipioDestinoDescricao.Caption = ""
    LblProdutoDescricao.Caption = ""
    LblParticipanteDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
        If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
        If TxtOperacao = "" Then TxtOperacao.SetFocus: Exit Sub
        If TxtPropTerc = "" Then TxtPropTerc.SetFocus: Exit Sub
        If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
        If TxtPorConta = "" Then TxtPorConta.SetFocus: Exit Sub
        If TxtModelo = "" Then TxtModelo.SetFocus: Exit Sub
        If TxtSituacao = "" Then TxtSituacao.SetFocus: Exit Sub
        If TxtSerie = "" Then TxtSerie.SetFocus: Exit Sub
        If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
        If Desenvolvimento = False Then
           If TxtChave = "" Then TxtChave.SetFocus: Exit Sub
           If TxtProduto = "" Then TxtProduto.SetFocus: Exit Sub
        End If
        If TxtEmissao = "" Then TxtEmissao.SetFocus: Exit Sub
        If TxtAquisicao = "" Then TxtAquisicao.SetFocus: Exit Sub
        If MVal(TxtTotal) = 0 And TxtSituacao <> "06" Then TxtTotal.SetFocus: Exit Sub
       'If TxtDesconto = "" Then TxtDesconto.SetFocus: Exit Sub
        If TxtCfop = "" Then TxtCfop.SetFocus: Exit Sub
        If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
        If TxtCstIcms = "" Then TxtCstIcms.SetFocus: Exit Sub
        'If TxtBaseIcms  = "" Then TxtBaseIcms.SetFocus : Exit Sub
        'If TxtAliquotaIcms  = "" Then TxtAliquotaIcms.SetFocus : Exit Sub
        'If TxtValorIcms  = "" Then TxtValorIcms.SetFocus : Exit Sub
        'If TxtReducao  = "" Then TxtReducao.SetFocus : Exit Sub
        'If TxtNTributado  = "" Then TxtNTributado.SetFocus : Exit Sub
        If TxtCstPisCofins = "" Then TxtCstPisCofins.SetFocus: Exit Sub
        If MVal(TxtBasePisCofins) = 0 Then TxtBasePisCofins.SetFocus: Exit Sub
        If MVal(TxtAliquotaPis) = 0 Then TxtAliquotaPis.SetFocus: Exit Sub
        If MVal(TxtValorPis) = 0 Then TxtValorPis.SetFocus: Exit Sub
        If MVal(TxtAliquotaCofins) = 0 Then TxtAliquotaCofins.SetFocus: Exit Sub
        If MVal(TxtValorCofins) = 0 Then TxtValorCofins.SetFocus: Exit Sub
        If TxtMunicipioOrigem = "" Then TxtMunicipioOrigem.SetFocus: Exit Sub
        If TxtMunicipioDestino = "" Then TxtMunicipioDestino.SetFocus: Exit Sub
        If TxtParticipante = "" Then TxtParticipante.SetFocus: Exit Sub
        If TxtCstIcms = "020" And MVal(TxtReducao) = 0 And TxtSituacao <> "06" Then TxtReducao.SetFocus: Exit Sub
        If TxtCstIcms = "000" And MVal(TxtReducao) <> 0 Then TxtReducao.SetFocus: Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivCte.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivCte"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivCte.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSobre" Then
        HelpPdf = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
        ViewPdf (HelpPdf)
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
            SQL = "SELECT Registro FROM LivCte WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivCte = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivCte.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
    TblLivCte.MoveFirst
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
    If TblLivCte.BOF Then Exit Sub
    TblLivCte.MovePrevious
    If TblLivCte.BOF Then Exit Sub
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
    If TblLivCte.EOF Then Exit Sub
    TblLivCte.MoveNext
    If TblLivCte.EOF Then Exit Sub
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
    TblLivCte.MoveLast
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
    Navega.SelStart = TblLivCte.AbsolutePosition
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
    TblLivCte.MoveFirst
    TblLivCte.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCte"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivCte"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivCte = AbreTabela.SqlSELECT(SQL)
    TblLivCte.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivCte"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivCte"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivCte = AbreTabela.SqlSELECT(SQL)
    TblLivCte.MoveFirst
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
Private Sub TxtRegistro_DblClick()
    If Opcao = "E" Or Opcao = "A" Or Opcao = "V" Then
        SQL = " SELECT MAX(Registro)" + Chr(13)
        SQL = SQL + "  FROM LivCte" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtRegistro = MNull(TblCons(0))
        End If
        Set TblCons = Nothing
        TxtRegistro.SelStart = 0
        TxtRegistro.SelLength = Len(TxtRegistro)
        TxtRegistro.BackColor = &H80000016
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
       SQL = "SELECT MAX(Registro) FROM LivCte WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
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
        FrmGridLivCte.Show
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivCte WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivCte = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCte.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtOperacao_GotFocus()
    If TxtRegistro <> "" And TxtOperacao = "" Then TxtOperacao = "1"
    TxtOperacao.SelStart = 0
    TxtOperacao.SelLength = Len(TxtOperacao)
    TxtOperacao.BackColor = &H80000016
End Sub
Private Sub TxtOperacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOperacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOperacao_LostFocus()
    TxtOperacao.BackColor = &H80000005
End Sub
Private Sub TxtPropTerc_GotFocus()
    If TxtRegistro <> "" And TxtPropTerc = "" Then TxtPropTerc = "0"
    TxtPropTerc.SelStart = 0
    TxtPropTerc.SelLength = Len(TxtPropTerc)
    TxtPropTerc.BackColor = &H80000016
End Sub
Private Sub TxtPropTerc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPropTerc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPropTerc_LostFocus()
    TxtPropTerc.BackColor = &H80000005
End Sub
Private Sub TxtTipo_GotFocus()
    If TxtRegistro <> "" And TxtTipo = "" Then TxtTipo = "0"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
End Sub
Private Sub TxtPorConta_GotFocus()
    TxtPorConta.SelStart = 0
    TxtPorConta.SelLength = Len(TxtPorConta)
    TxtPorConta.BackColor = &H80000016
End Sub
Private Sub TxtPorConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPorConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1") Or KeyAscii = Asc("2") Or KeyAscii = Asc("9")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPorConta_LostFocus()
    TxtPorConta.BackColor = &H80000005
End Sub
Private Sub TxtModelo_GotFocus()
    If TxtRegistro <> "" And TxtModelo = "" Then TxtModelo = "57"
    TxtModelo.SelStart = 0
    TxtModelo.SelLength = Len(TxtModelo)
    TxtModelo.BackColor = &H80000016
End Sub
Private Sub TxtModelo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModelo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtModelo_LostFocus()
    TxtModelo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtModelo) <> 0 Then
        TxtModelo = MFormat(TxtModelo, "##")
    End If
End Sub
Private Sub TxtSituacao_GotFocus()
    If TxtRegistro <> "" And TxtSituacao = "" Then TxtSituacao = "00"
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSituacao_LostFocus()
    TxtSituacao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSituacao) <> 0 Then
        TxtSituacao = MFormat(TxtSituacao, "##")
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSerie) <> 0 Then
        TxtSerie = MFormat(TxtSerie, "9#")
    End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDocumento) <> 0 Then
        TxtDocumento = MFormat(TxtDocumento, "999######")
        DispLblNavegacao
    End If
End Sub
Private Sub TxtChave_GotFocus()
    TxtChave.SelStart = 0
    TxtChave.SelLength = Len(TxtChave)
    TxtChave.BackColor = &H80000016
End Sub
Private Sub TxtChave_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChave_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChave_LostFocus()
    TxtChave.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtChave) <> 0 And Len(TxtChave) <> 44 Then
        MsgBox "Quantidade de Digitos Inválido !!!", vbExclamation, "Atenção  ! ! !"
        TxtChave.SetFocus
        Exit Sub
    End If
    If Len(TxtChave) <> 0 And TxtModelo <> "57" Then
        MsgBox "Especie de Documento não Admite ChaveCte !!!", vbExclamation, "Atenção  ! ! !"
        TxtChave = ""
        TxtChave.SetFocus
        Exit Sub
    End If
    If Len(TxtChave) = 0 And TxtModelo = "57" Then
        MsgBox "Especie de Documento Obriga a ChaveCte !!!", vbExclamation, "Atenção  ! ! !"
        Exit Sub
    End If
    If TxtModelo = "57" Then
        If MVal(Mid(TxtChave, 26, 9)) <> MVal(TxtDocumento) And TxtChave <> "" Then
            MsgBox "Chave Cte não é deste documento !!!", vbExclamation, "Atenção  ! ! !"
            TxtDocumento.SetFocus
            Exit Sub
        End If
        ChaveAcesso = Left(TxtChave, 43)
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
        If MVal(Right(TxtChave, 1)) <> MVal(DacKey) Then
            MsgBox "DAC da Chave Cte não confere !!!", vbExclamation, "Atenção  ! ! !"
            TxtChave.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmissao_GotFocus()
    If TxtRegistro <> "" And (TxtEmissao = "" Or Val(TxtEmissao) = 0) Then
        TxtEmissao = CStr(TblWorkEmp("Data"))
    End If
    TxtEmissao.SelStart = 0
    TxtEmissao.SelLength = Len(TxtEmissao)
    TxtEmissao.BackColor = &H80000016
End Sub
Private Sub TxtEmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmissao_LostFocus()
    TxtEmissao.BackColor = &H80000005
    If Len(TxtEmissao) <> 0 Then
        Set Foco = Me.TxtEmissao
        TxtEmissao = MFormat(TxtEmissao, "##/##/####")
    End If
End Sub
Private Sub TxtAquisicao_GotFocus()
    If TxtRegistro <> "" And (TxtAquisicao = "" Or Val(TxtAquisicao) = 0) Then
        TxtAquisicao = TxtEmissao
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAquisicao_LostFocus()
    TxtAquisicao.BackColor = &H80000005
    If Len(TxtAquisicao) <> 0 Then
        Set Foco = Me.TxtAquisicao
        TxtAquisicao = MFormat(TxtAquisicao, "##/##/####")
    End If
End Sub
Private Sub TxtTotal_GotFocus()
    TxtTotal.SelStart = 0
    TxtTotal.SelLength = Len(TxtTotal)
    TxtTotal.BackColor = &H80000016
End Sub
Private Sub TxtTotal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotal_LostFocus()
    TxtTotal.BackColor = &H80000005
    If Len(TxtTotal) <> 0 Then
        TxtTotal = MFormat(TxtTotal, "999999999999#,##")
    End If
    If TxtRegistro <> "" Then TxtReducao = MFormat(MVal(TxtTotal) - MVal(TxtBaseIcms), "999999999999#,##")
    If MVal(TxtReducao) < 0 Then TxtReducao = "0,00"
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        TxtDesconto = MFormat(TxtDesconto, "999999999999#,##")
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    If TxtRegistro <> "" And TxtCfop = "" Then TxtCfop = "5353"
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        TxtCfop = MFormat(TxtCfop, "####")
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    If TxtCfop = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(TxtCfop)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
        If TxtOperacao = "0" Then
            If Left(TxtCfop, 1) > "3" Then
                MsgBox "Cfop Inválido para a Operação", vbExclamation, "Atenção"
                TxtCfop = ""
                TxtCfop.SetFocus
                Exit Sub
            End If
        Else
            If Left(TxtCfop, 1) < "5" Then
                MsgBox "Cfop Inválido para a Operação", vbExclamation, "Atenção"
                TxtCfop = ""
                TxtCfop.SetFocus
                Exit Sub
            End If
        End If
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção"
            TxtCfop = ""
            TxtCfop.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    If TxtRegistro <> "" And TxtTipoMovimento = "" Then TxtTipoMovimento = "367"
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        TxtTipoMovimento = MFormat(TxtTipoMovimento, "###")
        DescricaoTipoMovimento
    End If
End Sub
Private Sub DescricaoTipoMovimento()
    If TxtTipoMovimento = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção"
            TxtTipoMovimento = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCstIcms_GotFocus()
    If TxtRegistro <> "" And TxtCstIcms = "" Then
       If MVal(TxtTotal) <> MVal(TxtBaseIcms) Then
          TxtCstIcms = "020"
       Else
          TxtCstIcms = "000"
       End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtCstIcms.SelStart = 0
    TxtCstIcms.SelLength = Len(TxtCstIcms)
    TxtCstIcms.BackColor = &H80000016
End Sub
Private Sub TxtCstIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstIcms = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCstIcms
        FrmGridLivSTributaria.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCstIcms_LostFocus()
    TxtCstIcms.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstIcms) <> 0 Then
        TxtCstIcms = MFormat(TxtCstIcms, "###")
        DescricaoCstIcms
        If TxtCstIcms = "000" Then
            If TxtSituacao <> "06" Then TxtBaseIcms = TxtTotal
            TxtValorIcms = MFormat(MVal(TxtBaseIcms) * MVal(TxtAliquotaIcms) / 100, "999999999999#,##")
            If TxtRegistro <> "" Then TxtReducao = MFormat(MVal(TxtTotal) - MVal(TxtBaseIcms), "999999999999#,##")
            If MVal(TxtReducao) < 0 Then TxtReducao = "0,00"
        End If
    End If
End Sub
Private Sub DescricaoCstIcms()
    If TxtCstIcms = "" Then Exit Sub
    SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(TxtCstIcms)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Descricao"), , "Atenção"
    Else
        If TxtCstIcms <> "" Then
            MsgBox "CstIcms Não Cadastrado", vbExclamation, "Atenção"
            TxtCstIcms = ""
            TxtCstIcms.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBaseicms_GotFocus()
    TxtBaseIcms.SelStart = 0
    TxtBaseIcms.SelLength = Len(TxtBaseIcms)
    TxtBaseIcms.BackColor = &H80000016
End Sub
Private Sub TxtBaseicms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseicms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseicms_LostFocus()
    TxtBaseIcms.BackColor = &H80000005
    If Len(TxtBaseIcms) <> 0 Then
        TxtBaseIcms = MFormat(TxtBaseIcms, "999999999999#,##")
        TxtValorIcms = MFormat(MVal(TxtBaseIcms) * MVal(TxtAliquotaIcms) / 100, "999999999999#,##")
        If TxtRegistro <> "" Then TxtReducao = MFormat(MVal(TxtTotal) - MVal(TxtBaseIcms), "999999999999#,##")
        If MVal(TxtReducao) < 0 Then TxtReducao = "0,00"
    End If
End Sub
Private Sub TxtAliquotaIcms_GotFocus()
    If TxtRegistro <> "" And TxtAliquotaIcms = "" Then TxtAliquotaIcms = "12,00"
    TxtAliquotaIcms.SelStart = 0
    TxtAliquotaIcms.SelLength = Len(TxtAliquotaIcms)
    TxtAliquotaIcms.BackColor = &H80000016
End Sub
Private Sub TxtAliquotaIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquotaIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliquotaIcms_LostFocus()
    TxtAliquotaIcms.BackColor = &H80000005
    If Len(TxtAliquotaIcms) <> 0 Then
        TxtAliquotaIcms = MFormat(TxtAliquotaIcms, "99#,##")
        TxtValorIcms = MFormat(MVal(TxtBaseIcms) * MVal(TxtAliquotaIcms) / 100, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorIcms_GotFocus()
    TxtValorIcms.SelStart = 0
    TxtValorIcms.SelLength = Len(TxtValorIcms)
    TxtValorIcms.BackColor = &H80000016
End Sub
Private Sub TxtValorIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorIcms_LostFocus()
    TxtValorIcms.BackColor = &H80000005
    If Len(TxtValorIcms) <> 0 Then
        TxtValorIcms = MFormat(TxtValorIcms, "999999999999#,##")
    End If
End Sub
Private Sub TxtReducao_GotFocus()
    If TxtRegistro <> "" Then TxtReducao = MFormat(MVal(TxtTotal) - MVal(TxtBaseIcms), "999999999999#,##")
    If MVal(TxtReducao) < 0 Then TxtReducao = "0,00"
    TxtReducao.SelStart = 0
    TxtReducao.SelLength = Len(TxtReducao)
    TxtReducao.BackColor = &H80000016
End Sub
Private Sub TxtReducao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtReducao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReducao_LostFocus()
    TxtReducao.BackColor = &H80000005
    If Len(TxtReducao) <> 0 Then
        TxtReducao = MFormat(TxtReducao, "999999999999#,##")
    End If
End Sub
Private Sub TxtNTributado_GotFocus()
    TxtNTributado.SelStart = 0
    TxtNTributado.SelLength = Len(TxtNTributado)
    TxtNTributado.BackColor = &H80000016
End Sub
Private Sub TxtNTributado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNTributado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNTributado_LostFocus()
    TxtNTributado.BackColor = &H80000005
    If Len(TxtNTributado) <> 0 Then
        TxtNTributado = MFormat(TxtNTributado, "999999999999#,##")
    End If
End Sub
Private Sub TxtCstPisCofins_GotFocus()
    If TxtCstPisCofins = "" Then TxtCstPisCofins = "01"
    MensStatusBar "[F1]-Grid"
    TxtCstPisCofins.SelStart = 0
    TxtCstPisCofins.SelLength = Len(TxtCstPisCofins)
    TxtCstPisCofins.BackColor = &H80000016
End Sub
Private Sub TxtCstPisCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstPisCofins = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCstPisCofins
        FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstPisCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCstPisCofins_LostFocus()
    TxtCstPisCofins.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstPisCofins) <> 0 Then
        TxtCstPisCofins = MFormat(TxtCstPisCofins, "##")
        DescricaoCstPisCofins
    End If
End Sub
Private Sub DescricaoCstPisCofins()
    If TxtCstPisCofins = "" Then Exit Sub
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPisCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
         MsgBox TblCons("Descricao"), , "Atenção"
    Else
        If TxtCstPisCofins <> "" Then
            MsgBox "CstPisCofins Não Cadastrado", vbExclamation, "Atenção"
            TxtCstPisCofins = ""
            TxtCstPisCofins.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBasePisCofins_GotFocus()
    If TxtBasePisCofins = "" Then TxtBasePisCofins = TxtTotal
    TxtBasePisCofins.SelStart = 0
    TxtBasePisCofins.SelLength = Len(TxtBasePisCofins)
    TxtBasePisCofins.BackColor = &H80000016
    
End Sub
Private Sub TxtBasePisCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBasePisCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBasePisCofins_LostFocus()
    TxtBasePisCofins.BackColor = &H80000005
    If Len(TxtBasePisCofins) <> 0 Then
        TxtBasePisCofins = MFormat(TxtBasePisCofins, "999999999999#,##")
        TxtValorPis = MFormat(MVal(TxtBasePisCofins) * MVal(TxtAliquotaPis) / 100, "999999999999#,##")
        TxtValorCofins = MFormat(MVal(TxtBasePisCofins) * MVal(TxtAliquotaCofins) / 100, "999999999999#,##")
    End If
End Sub
Private Sub TxtAliquotaPis_GotFocus()
    If TxtRegistro <> "" And TxtAliquotaPis = "" Then TxtAliquotaPis = "1,65"
    TxtAliquotaPis.SelStart = 0
    TxtAliquotaPis.SelLength = Len(TxtAliquotaPis)
    TxtAliquotaPis.BackColor = &H80000016
End Sub
Private Sub TxtAliquotaPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquotaPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliquotaPis_LostFocus()
    TxtAliquotaPis.BackColor = &H80000005
    If Len(TxtAliquotaPis) <> 0 Then
        TxtAliquotaPis = MFormat(TxtAliquotaPis, "99#,##")
        TxtValorPis = MFormat(MVal(TxtBasePisCofins) * MVal(TxtAliquotaPis) / 100, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorPis_GotFocus()
    TxtValorPis.SelStart = 0
    TxtValorPis.SelLength = Len(TxtValorPis)
    TxtValorPis.BackColor = &H80000016
End Sub
Private Sub TxtValorPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorPis_LostFocus()
    TxtValorPis.BackColor = &H80000005
    If Len(TxtValorPis) <> 0 Then
        TxtValorPis = MFormat(TxtValorPis, "999999999999#,##")
    End If
End Sub
Private Sub TxtAliquotaCofins_GotFocus()
    If TxtRegistro <> "" And TxtAliquotaCofins = "" Then TxtAliquotaCofins = "7,6"
    TxtAliquotaCofins.SelStart = 0
    TxtAliquotaCofins.SelLength = Len(TxtAliquotaCofins)
    TxtAliquotaCofins.BackColor = &H80000016
End Sub
Private Sub TxtAliquotaCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquotaCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliquotaCofins_LostFocus()
    TxtAliquotaCofins.BackColor = &H80000005
    If Len(TxtAliquotaCofins) <> 0 Then
        TxtAliquotaCofins = MFormat(TxtAliquotaCofins, "99#,##")
        TxtValorCofins = MFormat(MVal(TxtBasePisCofins) * MVal(TxtAliquotaCofins) / 100, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorCofins_GotFocus()
    TxtValorCofins.SelStart = 0
    TxtValorCofins.SelLength = Len(TxtValorCofins)
    TxtValorCofins.BackColor = &H80000016
End Sub
Private Sub TxtValorCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorCofins_LostFocus()
    TxtValorCofins.BackColor = &H80000005
    If Len(TxtValorCofins) <> 0 Then
        TxtValorCofins = MFormat(TxtValorCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtMunicipioOrigem_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtMunicipioOrigem.SelStart = 0
    TxtMunicipioOrigem.SelLength = Len(TxtMunicipioOrigem)
    TxtMunicipioOrigem.BackColor = &H80000016
End Sub
Private Sub TxtMunicipioOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtMunicipioOrigem = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtMunicipioOrigem
        FrmGridCadMunicipio.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtMunicipioOrigem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMunicipioOrigem_LostFocus()
    TxtMunicipioOrigem.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtMunicipioOrigem) <> 0 Then
        TxtMunicipioOrigem = MFormat(TxtMunicipioOrigem, "##-#####")
        DescricaoMunicipioOrigem
    End If
End Sub
Private Sub DescricaoMunicipioOrigem()
    If TxtMunicipioOrigem = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadMunicipio WHERE Codigo = " + MSqlStr(TxtMunicipioOrigem)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblMunicipioOrigemDescricao.Caption = TblCons("Nome")
    Else
        LblMunicipioOrigemDescricao.Caption = ""
        If TxtMunicipioOrigem <> "" Then
            MsgBox "MunicipioOrigem Não Cadastrado", vbExclamation, "Atenção"
            TxtMunicipioOrigem = ""
            TxtMunicipioOrigem.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtMunicipioDestino_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtMunicipioDestino.SelStart = 0
    TxtMunicipioDestino.SelLength = Len(TxtMunicipioDestino)
    TxtMunicipioDestino.BackColor = &H80000016
End Sub
Private Sub TxtMunicipioDestino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtMunicipioDestino = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtMunicipioDestino
        FrmGridCadMunicipio.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtMunicipioDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMunicipioDestino_LostFocus()
    TxtMunicipioDestino.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtMunicipioDestino) <> 0 Then
        TxtMunicipioDestino = MFormat(TxtMunicipioDestino, "##-#####")
        DescricaoMunicipioDestino
    End If
End Sub
Private Sub DescricaoMunicipioDestino()
    If TxtMunicipioDestino = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadMunicipio WHERE Codigo = " + MSqlStr(TxtMunicipioDestino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblMunicipioDestinoDescricao.Caption = TblCons("Nome")
    Else
        LblMunicipioDestinoDescricao.Caption = ""
        If TxtMunicipioDestino <> "" Then
            MsgBox "MunicipioDestino Não Cadastrado", vbExclamation, "Atenção"
            TxtMunicipioDestino = ""
            TxtMunicipioDestino.SetFocus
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção"
            TxtProduto = ""
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtParticipante_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtParticipante.SelStart = 0
    TxtParticipante.SelLength = Len(TxtParticipante)
    TxtParticipante.BackColor = &H80000016
End Sub
Private Sub TxtParticipante_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtParticipante = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtParticipante
        FrmGridCadDestinatario.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtParticipante_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtParticipante_LostFocus()
    TxtParticipante.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtParticipante) <> 0 Then
        TxtParticipante = MFormat(TxtParticipante, "#####-#")
        DescricaoParticipante
    End If
End Sub
Private Sub DescricaoParticipante()
    If TxtParticipante = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtParticipante)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblParticipanteDescricao.Caption = TblCons("Nome")
    Else
        LblParticipanteDescricao.Caption = ""
        If TxtParticipante <> "" Then
            MsgBox "Participante Não Cadastrado", vbExclamation, "Atenção"
            TxtParticipante = ""
            TxtParticipante.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
