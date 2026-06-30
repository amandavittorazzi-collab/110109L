VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCartDocumentoBaixa 
   AutoRedraw      =   -1  'True
   Caption         =   "Baixa de Documentos a Receber"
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
   Icon            =   "FrmCartDocumentoBaixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   450
      Width           =   11355
      Begin VB.Frame Frame2 
         Height          =   585
         Left            =   150
         TabIndex        =   88
         Top             =   4470
         Width           =   7935
         Begin VB.CheckBox ChkJurDesc 
            Caption         =   "Usar Parametros de Juros e Descontos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   2100
            TabIndex        =   89
            Top             =   180
            Value           =   1  'Checked
            Width           =   4485
         End
      End
      Begin VB.TextBox TxtLimiteDesconto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4710
         MaxLength       =   10
         TabIndex        =   26
         Top             =   1695
         Width           =   1200
      End
      Begin VB.TextBox TxtDescontoConcedido 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6680
         MaxLength       =   16
         TabIndex        =   28
         Top             =   1695
         Width           =   1400
      End
      Begin VB.TextBox TxtBoleto 
         Height          =   285
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   24
         Top             =   1695
         Width           =   2500
      End
      Begin VB.TextBox TxtTipoRecebimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   36
         Top             =   2595
         Width           =   480
      End
      Begin VB.TextBox TxtTipoEntrada 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   21
         Top             =   1395
         Width           =   480
      End
      Begin VB.TextBox TxtParcial 
         Alignment       =   2  'Center
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   5400
         MaxLength       =   2
         TabIndex        =   6
         Top             =   495
         Width           =   420
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   1125
         Left            =   8500
         TabIndex        =   69
         Top             =   3930
         Width           =   2805
         _Version        =   65536
         _ExtentX        =   4948
         _ExtentY        =   1984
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
         Begin VB.TextBox TxtFinanceiroOk 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   975
            MaxLength       =   1
            TabIndex        =   71
            Top             =   180
            Width           =   250
         End
         Begin VB.TextBox TxtPagarOk 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2460
            MaxLength       =   1
            TabIndex        =   73
            Top             =   180
            Width           =   250
         End
         Begin VB.TextBox TxtPedido 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1740
            MaxLength       =   9
            TabIndex        =   75
            Top             =   465
            Width           =   990
         End
         Begin VB.TextBox TxtUsuario 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1470
            MaxLength       =   10
            TabIndex        =   77
            Top             =   765
            Width           =   1260
         End
         Begin VB.Label LblFinanceiroOk 
            AutoSize        =   -1  'True
            Caption         =   "&Financeiro :"
            Height          =   210
            Left            =   105
            TabIndex        =   70
            Top             =   195
            Width           =   840
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "&Pagar :"
            Height          =   210
            Left            =   1785
            TabIndex        =   72
            Top             =   195
            Width           =   510
         End
         Begin VB.Label LblPedido 
            AutoSize        =   -1  'True
            Caption         =   "&Pedido/Processo :"
            Height          =   210
            Left            =   105
            TabIndex        =   74
            Top             =   495
            Width           =   1305
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Usuário :"
            Height          =   210
            Left            =   105
            TabIndex        =   76
            Top             =   795
            Width           =   645
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   2055
         Left            =   8500
         TabIndex        =   47
         Top             =   150
         Width           =   2800
         _Version        =   65536
         _ExtentX        =   4939
         _ExtentY        =   3625
         _StockProps     =   14
         Caption         =   "REMESSA"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Font3D          =   1
         Begin VB.TextBox TxtRemessaOk 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2460
            MaxLength       =   1
            TabIndex        =   59
            Top             =   1710
            Width           =   250
         End
         Begin VB.TextBox TxtRetornoData 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1515
            MaxLength       =   10
            TabIndex        =   57
            Top             =   1400
            Width           =   1200
         End
         Begin VB.TextBox TxtRemessaData 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1515
            MaxLength       =   10
            TabIndex        =   55
            Top             =   1100
            Width           =   1200
         End
         Begin VB.TextBox TxtRemessaConta 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1995
            MaxLength       =   6
            TabIndex        =   51
            Top             =   500
            Width           =   720
         End
         Begin VB.TextBox TxtRemessaAgencia 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1875
            MaxLength       =   7
            TabIndex        =   53
            Top             =   800
            Width           =   840
         End
         Begin VB.TextBox TxtRemessaBanco 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2115
            MaxLength       =   3
            TabIndex        =   49
            Top             =   200
            Width           =   580
         End
         Begin VB.Label LblRemessaoOk 
            AutoSize        =   -1  'True
            Caption         =   "&Transmitido :"
            Height          =   210
            Left            =   105
            TabIndex        =   58
            Top             =   1695
            Width           =   915
         End
         Begin VB.Label LblRetornoData 
            AutoSize        =   -1  'True
            Caption         =   "&Retorno :"
            Height          =   210
            Left            =   105
            TabIndex        =   56
            Top             =   1395
            Width           =   660
         End
         Begin VB.Label LblRemessaData 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   105
            TabIndex        =   54
            Top             =   1095
            Width           =   420
         End
         Begin VB.Label LblRemessaoConta 
            AutoSize        =   -1  'True
            Caption         =   "&Conta :"
            Height          =   210
            Left            =   105
            TabIndex        =   50
            Top             =   495
            Width           =   510
         End
         Begin VB.Label LblRemessaAgencia 
            AutoSize        =   -1  'True
            Caption         =   "&Agencia :"
            Height          =   210
            Left            =   105
            TabIndex        =   52
            Top             =   795
            Width           =   690
         End
         Begin VB.Label LblRemessaBanco 
            AutoSize        =   -1  'True
            Caption         =   "&Banco :"
            Height          =   210
            Left            =   105
            TabIndex        =   48
            Top             =   195
            Width           =   555
         End
      End
      Begin Threed.SSFrame FraPagamento 
         Height          =   1605
         Left            =   8500
         TabIndex        =   60
         Top             =   2280
         Width           =   2805
         _Version        =   65536
         _ExtentX        =   4948
         _ExtentY        =   2831
         _StockProps     =   14
         Caption         =   "RECEBIMENTO"
         ForeColor       =   32768
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Font3D          =   2
         Begin VB.TextBox TxtValorDescontos 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   930
            MaxLength       =   16
            TabIndex        =   68
            Top             =   1185
            Width           =   1800
         End
         Begin VB.TextBox TxtValorJuros 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   930
            MaxLength       =   16
            TabIndex        =   66
            Top             =   885
            Width           =   1800
         End
         Begin VB.TextBox TxtValorPago 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   930
            MaxLength       =   16
            TabIndex        =   64
            Top             =   585
            Width           =   1800
         End
         Begin VB.TextBox TxtPagamento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1530
            MaxLength       =   10
            TabIndex        =   62
            Top             =   285
            Width           =   1200
         End
         Begin VB.Label LblValorDescontos 
            AutoSize        =   -1  'True
            Caption         =   "&Descontos :"
            Height          =   210
            Left            =   75
            TabIndex        =   67
            Top             =   1185
            Width           =   870
         End
         Begin VB.Label LblValorJuros 
            AutoSize        =   -1  'True
            Caption         =   "&Juros :"
            Height          =   210
            Left            =   75
            TabIndex        =   65
            Top             =   885
            Width           =   495
         End
         Begin VB.Label LblValorPago 
            AutoSize        =   -1  'True
            Caption         =   "&Valor  :"
            Height          =   210
            Left            =   75
            TabIndex        =   63
            Top             =   585
            Width           =   525
         End
         Begin VB.Label LblPagamento 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   75
            TabIndex        =   61
            Top             =   285
            Width           =   420
         End
      End
      Begin VB.TextBox TxtBarraLote 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7350
         MaxLength       =   6
         TabIndex        =   43
         Top             =   3195
         Width           =   720
      End
      Begin VB.TextBox TxtBarra 
         Height          =   315
         Left            =   1200
         MaxLength       =   47
         TabIndex        =   41
         Top             =   3195
         Width           =   5670
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   10
         Top             =   495
         Width           =   850
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   2910
         MaxLength       =   2
         TabIndex        =   2
         Top             =   495
         Width           =   420
      End
      Begin VB.TextBox TxtEspecie 
         Alignment       =   2  'Center
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   4140
         MaxLength       =   2
         TabIndex        =   4
         Top             =   495
         Width           =   420
      End
      Begin VB.TextBox TxtDocumento 
         Alignment       =   2  'Center
         ForeColor       =   &H00004000&
         Height          =   285
         Left            =   6860
         MaxLength       =   9
         TabIndex        =   8
         Top             =   495
         Width           =   1200
      End
      Begin VB.TextBox TxtDevedor 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   7
         TabIndex        =   12
         Top             =   795
         Width           =   930
      End
      Begin VB.TextBox TxtEmissao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   15
         Top             =   1095
         Width           =   1200
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6150
         MaxLength       =   16
         TabIndex        =   19
         Top             =   1095
         Width           =   1920
      End
      Begin VB.TextBox TxtVencimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3630
         MaxLength       =   10
         TabIndex        =   17
         Top             =   1095
         Width           =   1200
      End
      Begin VB.TextBox TxtAssociado 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   30
         Top             =   1995
         Width           =   480
      End
      Begin VB.TextBox TxtLocal 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   2
         TabIndex        =   33
         Top             =   2295
         Width           =   450
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   39
         Top             =   2895
         Width           =   6890
      End
      Begin VB.TextBox TxtNotasQuantidade 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   3
         TabIndex        =   45
         Top             =   3840
         Width           =   975
      End
      Begin VB.TextBox TxtNotasNumeracao 
         Height          =   885
         Left            =   1200
         MaxLength       =   256
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   46
         Top             =   3540
         Width           =   6915
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   78
         Top             =   5130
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
         TabIndex        =   79
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCartDocumentoBaixa.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   80
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCartDocumentoBaixa.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   81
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
         TabIndex        =   82
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCartDocumentoBaixa.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   83
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCartDocumentoBaixa.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   84
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCartDocumentoBaixa.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5550
         TabIndex        =   85
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptDevedor 
         Caption         =   "Devedor"
         Height          =   195
         Left            =   7360
         TabIndex        =   86
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
         Top             =   5460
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
         Left            =   60
         Top             =   5310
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
               Picture         =   "FrmCartDocumentoBaixa.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCartDocumentoBaixa.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "&Data Desc :"
         Height          =   210
         Left            =   3800
         TabIndex        =   25
         Top             =   1695
         Width           =   840
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Vr.Desc :"
         Height          =   210
         Left            =   5950
         TabIndex        =   27
         Top             =   1695
         Width           =   690
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "&Boleto :"
         Height          =   210
         Left            =   150
         TabIndex        =   23
         Top             =   1695
         Width           =   540
      End
      Begin VB.Label LblTipoRecebimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1695
         TabIndex        =   37
         Top             =   2595
         Width           =   6375
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Receb.:"
         Height          =   210
         Left            =   150
         TabIndex        =   35
         Top             =   2595
         Width           =   900
      End
      Begin VB.Label LblTipoEntradaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1695
         TabIndex        =   22
         Top             =   1395
         Width           =   6375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Entrada :"
         Height          =   210
         Left            =   150
         TabIndex        =   20
         Top             =   1395
         Width           =   990
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Parcial  :"
         Height          =   210
         Left            =   4755
         TabIndex        =   5
         Top             =   495
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Lote:"
         Height          =   210
         Left            =   6930
         TabIndex        =   42
         Top             =   3195
         Width           =   360
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   9
         Top             =   495
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   2145
         TabIndex        =   1
         Top             =   495
         Width           =   720
      End
      Begin VB.Label LblEspecie 
         AutoSize        =   -1  'True
         Caption         =   "&Espécie :"
         Height          =   210
         Left            =   3420
         TabIndex        =   3
         Top             =   495
         Width           =   660
      End
      Begin VB.Label LblDocumento 
         AutoSize        =   -1  'True
         Caption         =   "&Documento :"
         Height          =   210
         Left            =   5895
         TabIndex        =   7
         Top             =   495
         Width           =   900
      End
      Begin VB.Label LblDevedor 
         AutoSize        =   -1  'True
         Caption         =   "&Devedor :"
         Height          =   210
         Left            =   150
         TabIndex        =   11
         Top             =   795
         Width           =   705
      End
      Begin VB.Label LblDevedorDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2130
         TabIndex        =   13
         Top             =   795
         Width           =   5925
      End
      Begin VB.Label LblEmissao 
         AutoSize        =   -1  'True
         Caption         =   "&Emissão :"
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   1095
         Width           =   690
      End
      Begin VB.Label LblValor 
         AutoSize        =   -1  'True
         Caption         =   "&Valor :"
         Height          =   210
         Left            =   5460
         TabIndex        =   18
         Top             =   1095
         Width           =   480
      End
      Begin VB.Label LblVencimento 
         AutoSize        =   -1  'True
         Caption         =   "&Vencimento :"
         Height          =   210
         Left            =   2640
         TabIndex        =   16
         Top             =   1095
         Width           =   945
      End
      Begin VB.Label LblAssociado 
         AutoSize        =   -1  'True
         Caption         =   "&Associado :"
         Height          =   210
         Left            =   150
         TabIndex        =   29
         Top             =   1995
         Width           =   870
      End
      Begin VB.Label LblAssociadoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1710
         TabIndex        =   31
         Top             =   1995
         Width           =   6360
      End
      Begin VB.Label LblLocal 
         AutoSize        =   -1  'True
         Caption         =   "&Local :"
         Height          =   210
         Left            =   150
         TabIndex        =   32
         Top             =   2295
         Width           =   480
      End
      Begin VB.Label LblLocalDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1680
         TabIndex        =   34
         Top             =   2295
         Width           =   6390
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   150
         TabIndex        =   38
         Top             =   2895
         Width           =   990
      End
      Begin VB.Label LblBarra 
         AutoSize        =   -1  'True
         Caption         =   "&Barra :"
         Height          =   210
         Left            =   150
         TabIndex        =   40
         Top             =   3195
         Width           =   495
      End
      Begin VB.Label LblNotasQuantidade 
         AutoSize        =   -1  'True
         Caption         =   "&Documentos :"
         Height          =   210
         Left            =   150
         TabIndex        =   44
         Top             =   3540
         Width           =   990
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   87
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
            Object.Visible         =   0   'False
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
            Object.Visible         =   0   'False
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCartDocumentoBaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCartDocumento As Recordset
Dim TblCartDocumentoAux As Recordset
Dim Registro As String
Dim JaBaixadoOk As Boolean
Dim ParcialOk As Boolean
Dim Saldo As Double
Dim EspeciePadrao As String
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    Ativa_Botao
    On Error Resume Next: Transfer = "APENAS CALCULO": FrmVendaStatus.Show: On Error GoTo 0
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
'*******************************************************************************************************************************
Private Sub Ativa_Botao()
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
    OptDevedor.Visible = False
    OptRegistro.Value = False
    OptDevedor.Value = False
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
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtEspecie.Enabled = True
    ' TxtParcial.Enabled = True
    TxtDocumento.Enabled = True
    ' TxtDevedor.Enabled = True
    ' TxtEmissao.Enabled = True
    ' TxtValor.Enabled = True
    ' TxtTipoEntrada.Enabled = True
    ' TxtBoleto.Enabled = True
    ' TxtLimiteDesconto.Enabled = True
    ' TxtDescontoConcedido.Enabled = True
    ' TxtVencimento.Enabled = True
    ' TxtAssociado.Enabled = True
    TxtLocal.Enabled = True
    TxtTipoRecebimento.Enabled = True
    TxtPagamento.Enabled = True
    TxtValorPago.Enabled = True
    ' TxtValorJuros.Enabled = True
    ' TxtValorDescontos.Enabled = True
    ' TxtObservacao.Enabled = True
    ' TxtPedido.Enabled = True
    ' TxtUsuario.Enabled = True
    ' TxtBarra.Enabled = True
    ' TxtBarraLote.Enabled = True
    ' TxtRemessaBanco.Enabled = True
    ' TxtRemessaAgencia.Enabled = True
    ' TxtRemessaConta.Enabled = True
    ' TxtRemessaData.Enabled = True
    ' TxtRetornoData.Enabled = True
    ' TxtNotasQuantidade.Enabled = True
    ' TxtNotasNumeracao.Enabled = True
    ' TxtFinanceiroOk.Enabled = True
    ' TxtPagarOk.Enabled = True
    ' TxtRemessaOk.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtEspecie.Enabled = False
    TxtParcial.Enabled = False
    TxtDocumento.Enabled = False
    TxtDevedor.Enabled = False
    TxtEmissao.Enabled = False
    TxtValor.Enabled = False
    TxtTipoEntrada.Enabled = False
    TxtTipoRecebimento.Enabled = False
    TxtBoleto.Enabled = False
    TxtLimiteDesconto.Enabled = False
    TxtDescontoConcedido.Enabled = False
    TxtVencimento.Enabled = False
    TxtPagamento.Enabled = False
    TxtAssociado.Enabled = False
    TxtLocal.Enabled = False
    TxtValorPago.Enabled = False
    TxtValorJuros.Enabled = False
    TxtValorDescontos.Enabled = False
    TxtObservacao.Enabled = False
    TxtPedido.Enabled = False
    TxtUsuario.Enabled = False
    TxtBarra.Enabled = False
    TxtBarraLote.Enabled = False
    TxtRemessaBanco.Enabled = False
    TxtRemessaAgencia.Enabled = False
    TxtRemessaConta.Enabled = False
    TxtRemessaData.Enabled = False
    TxtRetornoData.Enabled = False
    TxtNotasQuantidade.Enabled = False
    TxtNotasNumeracao.Enabled = False
    TxtFinanceiroOk.Enabled = False
    TxtPagarOk.Enabled = False
    TxtRemessaOk.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CartDocumento WHERE Registro = " + AspTip + TblCartDocumento("Registro") + AspTip
    Set TblCartDocumentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCartDocumentoAux("Registro"))) Then TxtRegistro = TblCartDocumentoAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblCartDocumentoAux("Empresa"))) Then TxtEmpresa = TblCartDocumentoAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblCartDocumentoAux("Especie"))) Then TxtEspecie = TblCartDocumentoAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCartDocumentoAux("Parcial"))) Then TxtParcial = TblCartDocumentoAux("Parcial") Else TxtParcial = ""
    If Not (IsNull(TblCartDocumentoAux("Documento"))) Then TxtDocumento = TblCartDocumentoAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCartDocumentoAux("Devedor"))) Then TxtDevedor = TblCartDocumentoAux("Devedor") Else TxtDevedor = ""
    If Not (IsNull(TblCartDocumentoAux("Emissao"))) Then TxtEmissao = TblCartDocumentoAux("Emissao") Else TxtEmissao = ""
    If Not (IsNull(TblCartDocumentoAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = TblCartDocumentoAux("Valor"): Mascara: TxtValor = MascRet
    If Not (IsNull(TblCartDocumentoAux("TipoEntrada"))) Then TxtTipoEntrada = TblCartDocumentoAux("TipoEntrada") Else TxtTipoEntrada = ""
    If Not (IsNull(TblCartDocumentoAux("TipoRecebimento"))) Then TxtTipoRecebimento = TblCartDocumentoAux("TipoRecebimento") Else TxtTipoRecebimento = ""
    If Not (IsNull(TblCartDocumentoAux("Boleto"))) Then TxtBoleto = TblCartDocumentoAux("Boleto") Else TxtBoleto = ""
    If Not (IsNull(TblCartDocumentoAux("LimiteDesconto"))) Then TxtLimiteDesconto = TblCartDocumentoAux("LimiteDesconto") Else TxtLimiteDesconto = ""
    If Not (IsNull(TblCartDocumentoAux("DescontoConcedido"))) Then MascTip = "999999999999#,##": MascCpo = TblCartDocumentoAux("DescontoConcedido"): Mascara: TxtDescontoConcedido = MascRet
    If Not (IsNull(TblCartDocumentoAux("Vencimento"))) Then TxtVencimento = TblCartDocumentoAux("Vencimento") Else TxtVencimento = ""
    If Not (IsNull(TblCartDocumentoAux("Pagamento"))) Then TxtPagamento = TblCartDocumentoAux("Pagamento") Else TxtPagamento = ""
    If Not (IsNull(TblCartDocumentoAux("Associado"))) Then TxtAssociado = TblCartDocumentoAux("Associado") Else TxtAssociado = ""
    If Not (IsNull(TblCartDocumentoAux("Local"))) Then TxtLocal = TblCartDocumentoAux("Local") Else TxtLocal = ""
    If Not (IsNull(TblCartDocumentoAux("ValorPago"))) Then MascTip = "999999999999#,##": MascCpo = TblCartDocumentoAux("ValorPago"): Mascara: TxtValorPago = MascRet
    If Not (IsNull(TblCartDocumentoAux("ValorJuros"))) Then MascTip = "999999999999#,##": MascCpo = TblCartDocumentoAux("ValorJuros"): Mascara: TxtValorJuros = MascRet
    If Not (IsNull(TblCartDocumentoAux("ValorDescontos"))) Then MascTip = "999999999999#,##": MascCpo = TblCartDocumentoAux("ValorDescontos"): Mascara: TxtValorDescontos = MascRet
    If Not (IsNull(TblCartDocumentoAux("Observacao"))) Then TxtObservacao = TblCartDocumentoAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblCartDocumentoAux("Pedido"))) Then TxtPedido = TblCartDocumentoAux("Pedido") Else TxtPedido = ""
    If Not (IsNull(TblCartDocumentoAux("Usuario"))) Then TxtUsuario = TblCartDocumentoAux("Usuario") Else TxtUsuario = ""
    If Not (IsNull(TblCartDocumentoAux("Barra"))) Then TxtBarra = TblCartDocumentoAux("Barra") Else TxtBarra = ""
    If Not (IsNull(TblCartDocumentoAux("BarraLote"))) Then TxtBarraLote = TblCartDocumentoAux("BarraLote") Else TxtBarraLote = ""
    If Not (IsNull(TblCartDocumentoAux("RemessaBanco"))) Then TxtRemessaBanco = TblCartDocumentoAux("RemessaBanco") Else TxtRemessaBanco = ""
    If Not (IsNull(TblCartDocumentoAux("RemessaAgencia"))) Then TxtRemessaAgencia = TblCartDocumentoAux("RemessaAgencia") Else TxtRemessaAgencia = ""
    If Not (IsNull(TblCartDocumentoAux("RemessaConta"))) Then TxtRemessaConta = TblCartDocumentoAux("RemessaConta") Else TxtRemessaConta = ""
    If Not (IsNull(TblCartDocumentoAux("RemessaData"))) Then TxtRemessaData = TblCartDocumentoAux("RemessaData") Else TxtRemessaData = ""
    If Not (IsNull(TblCartDocumentoAux("RetornoData"))) Then TxtRetornoData = TblCartDocumentoAux("RetornoData") Else TxtRetornoData = ""
    If Not (IsNull(TblCartDocumentoAux("NotasQuantidade"))) Then MascTip = "99#": MascCpo = TblCartDocumentoAux("NotasQuantidade"): Mascara: TxtNotasQuantidade = MascRet
    If Not (IsNull(TblCartDocumentoAux("NotasNumeracao"))) Then TxtNotasNumeracao = TblCartDocumentoAux("NotasNumeracao") Else TxtNotasNumeracao = ""
    If Not (IsNull(TblCartDocumentoAux("FinanceiroOk"))) Then TxtFinanceiroOk = TblCartDocumentoAux("FinanceiroOk") Else TxtFinanceiroOk = ""
    If Not (IsNull(TblCartDocumentoAux("PagarOk"))) Then TxtPagarOk = TblCartDocumentoAux("PagarOk") Else TxtPagarOk = ""
    If Not (IsNull(TblCartDocumentoAux("RemessaOK"))) Then TxtRemessaOk = TblCartDocumentoAux("RemessaOK") Else TxtRemessaOk = ""
    DescricaoDevedor
    DescricaoTipoEntrada
    DescricaoTipoRecebimento
    DescricaoAssociado
    DescricaoLocal
    Registro = TxtRegistro
    If TxtUsuario = "" And TxtDocumento <> "" Then TxtUsuario = UsuarioOracle
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If TxtValorJuros = "" Then TxtValorJuros = "0"
    If TxtValorDescontos = "" Then TxtValorDescontos = "0"
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = TxtEspecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Parcial": CpoTxt(NCpo) = TxtParcial: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "######-##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Devedor": CpoTxt(NCpo) = TxtDevedor: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = TxtEmissao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = TxtValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TxtTipoEntrada: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoRecebimento": CpoTxt(NCpo) = TxtTipoRecebimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Boleto": CpoTxt(NCpo) = TxtBoleto: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "LimiteDesconto": CpoTxt(NCpo) = TxtLimiteDesconto: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoConcedido": CpoTxt(NCpo) = TxtDescontoConcedido: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vencimento": CpoTxt(NCpo) = TxtVencimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamento": CpoTxt(NCpo) = TxtPagamento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TxtLocal: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorPago": CpoTxt(NCpo) = TxtValorPago: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorJuros": CpoTxt(NCpo) = TxtValorJuros: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorDescontos": CpoTxt(NCpo) = TxtValorDescontos: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = TxtPedido: CpoMas(NCpo) = "A9"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = TxtUsuario: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = TxtBarra: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "BarraLote": CpoTxt(NCpo) = TxtBarraLote: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "RemessaBanco": CpoTxt(NCpo) = TxtRemessaBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "RemessaAgencia": CpoTxt(NCpo) = TxtRemessaAgencia: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "RemessaConta": CpoTxt(NCpo) = TxtRemessaConta: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "RemessaData": CpoTxt(NCpo) = TxtRemessaData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "RetornoData": CpoTxt(NCpo) = TxtRetornoData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "NotasQuantidade": CpoTxt(NCpo) = TxtNotasQuantidade: CpoMas(NCpo) = "99#"
    NCpo = NCpo + 1: Cpo(NCpo) = "NotasNumeracao": CpoTxt(NCpo) = TxtNotasNumeracao: CpoMas(NCpo) = "A256"
    NCpo = NCpo + 1: Cpo(NCpo) = "FinanceiroOk": CpoTxt(NCpo) = TxtFinanceiroOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = TxtPagarOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "RemessaOk": CpoTxt(NCpo) = TxtRemessaOk: CpoMas(NCpo) = "A1"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM CartDocumento WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        TxtRegistro = PSqlRegSeq("CartDocumento")
        CpoTxt(1) = TxtRegistro
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM CartDocumento WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            '********************************************************************************************************************
            TxtRegistro = PSqlRegSeq("CartDocumento")
            CpoTxt(1) = TxtRegistro
            '********************************************************************************************************************
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO CartDocumento(" + Chr(13)
        '************************************************************************************************************************
        CpoTxt(1) = TxtRegistro   ' ATENCAO
        '************************************************************************************************************************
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
        Screen.MousePointer = 0
        If Mult = True Then
            If ParcialOk = False Then
                MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
            End If
            Exit Sub
        End If
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CartDocumento SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    Exit Sub
End Sub
Private Sub Limpa_Campos()
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtEspecie = ""
    TxtParcial = ""
    TxtDocumento = ""
    TxtDevedor = ""
    TxtEmissao = ""
    TxtValor = ""
    TxtTipoEntrada = ""
    TxtTipoRecebimento = ""
    TxtBoleto = ""
    TxtLimiteDesconto = ""
    TxtDescontoConcedido = ""
    TxtVencimento = ""
    TxtPagamento = ""
    TxtAssociado = ""
    TxtLocal = ""
    TxtValorPago = ""
    TxtValorJuros = ""
    TxtValorDescontos = ""
    TxtObservacao = ""
    TxtPedido = ""
    TxtUsuario = ""
    TxtBarra = ""
    TxtBarraLote = ""
    TxtRemessaBanco = ""
    TxtRemessaAgencia = ""
    TxtRemessaConta = ""
    TxtRemessaData = ""
    TxtRetornoData = ""
    TxtNotasQuantidade = ""
    TxtNotasNumeracao = ""
    TxtFinanceiroOk = ""
    TxtPagarOk = ""
    TxtRemessaOk = ""
    LblDevedorDescricao.Caption = ""
    LblTipoEntradaDescricao.Caption = ""
    LblTipoRecebimentoDescricao.Caption = ""
    LblAssociadoDescricao.Caption = ""
    LblLocalDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    LblValorPago = "&Valor  :"
    LblValorDescontos = "Desconto : "
End Sub
Private Sub Botao_Gravar()
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
    ' If TxtParcial = "" Then TxtParcial.SetFocus: Exit Sub
    If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
    If TxtDevedor = "" Then TxtDevedor.SetFocus: Exit Sub
    If TxtEmissao = "" Then TxtEmissao.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    If TxtTipoEntrada = "" Then TxtTipoEntrada.SetFocus: Exit Sub
    If TxtTipoRecebimento = "" Then TxtTipoRecebimento.SetFocus: Exit Sub
    ' If TxtBoleto = "" Then TxtBoleto.SetFocus: Exit Sub
    '   If TxtLimiteDesconto = "" Then TxtLimiteDesconto.SetFocus: Exit Sub
    '  If TxtDescontoConcedido = "" Then TxtDescontoConcedido.SetFocus: Exit Sub
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    ' If TxtPagamento = "" Then TxtPagamento.SetFocus: Exit Sub
    If TxtAssociado = "" Then TxtAssociado.SetFocus: Exit Sub
    If TxtLocal = "" Then TxtLocal.SetFocus: Exit Sub
    ' If TxtValorPago = "" Then TxtValorPago.SetFocus: Exit Sub
    ' If TxtValorJuros = "" Then TxtValorJuros.SetFocus: Exit Sub
    ' If TxtValorDescontos = "" Then TxtValorDescontos.SetFocus: Exit Sub
    ' If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    ' If TxtPedido = "" Then TxtPedido.SetFocus: Exit Sub
    ' If TxtUsuario = "" Then TxtUsuario.SetFocus: Exit Sub
    ' If TxtBarra = "" Then TxtBarra.SetFocus: Exit Sub
    ' If TxtBarraLote = "" Then TxtBarraLote.SetFocus: Exit Sub
    ' If TxtRemessaBanco = "" Then TxtRemessaBanco.SetFocus: Exit Sub
    ' If TxtRemessaAgencia = "" Then TxtRemessaAgencia.SetFocus: Exit Sub
    ' If TxtRemessaConta = "" Then TxtRemessaConta.SetFocus: Exit Sub
    ' If TxtRemessaData = "" Then TxtRemessaData.SetFocus: Exit Sub
    ' If TxtRetornoData = "" Then TxtRetornoData.SetFocus: Exit Sub
    ' If TxtNotasQuantidade = "" Then TxtNotasQuantidade.SetFocus: Exit Sub
    ' If TxtNotasNumeracao = "" Then TxtNotasNumeracao.SetFocus: Exit Sub
    ' If TxtFinanceiroOk = "" Then TxtFinanceiroOk.SetFocus: Exit Sub
    ' If TxtPagarOk = "" Then TxtPagarOk.SetFocus: Exit Sub
    ' If TxtRemessaOk = "" Then TxtRemessaOk.SetFocus: Exit Sub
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
        TxtEmpresa = TblWorkEmp("Empresa")
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEmpresa = TblWorkEmp("Empresa")
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar/Baixar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEmpresa = TblWorkEmp("Empresa")
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEmpresa = TblWorkEmp("Empresa")
        TxtEmpresa.SetFocus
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
        OptDevedor.Visible = True
        Navega.Visible = True
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CartDocumento.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CartDocumento"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCartDocumento.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    '****************************************************************************************************************************
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If
   '****************************************************************************************************************************
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CartDocumento Where Registro = " + MSqlStr(TxtRegistro)
            Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
            If Not (TblCartDocumento.EOF) Then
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
    OptRegistro_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    If ParcialOk = False Then
        Gravar_Tabela
    Else
        VrDocumento = TxtValor
        VrPago = TxtValorPago
        VrSaldo = TxtValorDescontos
        Parcial = TxtParcial
        Pagamento = TxtPagamento
        '************************************************************************************************************************
        TxtValor = VrSaldo
        TxtValorPago = ""
        TxtValorDescontos = ""
        TxtParcial = ""
        TxtPagamento = ""
        Gravar_Tabela
        '************************************************************************************************************************
        Opcao = "I"
        TxtParcial = Parcial
        TxtValor = VrPago
        TxtValorPago = VrPago
        TxtValorDescontos = ""
        TxtPagamento = Pagamento
        Gravar_Tabela
        Opcao = "A"
    End If
    Especie = TxtEspecie
    If Especie = "DD" Then Especie = EspeciePadrao
    Limpa_Campos
    TxtEspecie = Especie
    TxtEmpresa = TblWorkEmp("Empresa")
10
    Gravar.Enabled = False
    TxtEspecie.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCartDocumento.MoveFirst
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
    If TblCartDocumento.BOF Then Exit Sub
    TblCartDocumento.MovePrevious
    If TblCartDocumento.BOF Then Exit Sub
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
    If TblCartDocumento.EOF Then Exit Sub
    TblCartDocumento.MoveNext
    If TblCartDocumento.EOF Then Exit Sub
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
    TblCartDocumento.MoveLast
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
    TblCartDocumento.MoveFirst
    TblCartDocumento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CartDocumento"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Pagamento Is Null"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Registro FROM CartDocumento"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Pagamento Is Null"
    SQL = SQL + " ORDER BY Registro"
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    TblCartDocumento.MoveFirst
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
Private Sub OptDevedor_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CartDocumento"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Pagamento Is Null"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM CartDocumento"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Pagamento Is Null"
    SQL = SQL + " ORDER BY Devedor"
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    TblCartDocumento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptDevedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "I" Then
        '************************************************************************************************************************
        TxtRegistro = PSqlRegSeq("CartDocumento")
        '************************************************************************************************************************
    End If
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.BackColor = &H80000005
    TxtEspecie.BackColor = &H80000005
    TxtParcial.BackColor = &H80000005
    TxtDocumento.BackColor = &H80000005
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridCartDocumento.Show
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
    ' If TxtRegistro = "" Then
    '     Limpa_Campos
    '     Ativa_Botao
    '     Exit Sub
    ' End If
    If TxtRegistro = "" Then Exit Sub
    MascTip = "######": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    SQL = "SELECT Registro,Empresa,Pagamento FROM CartDocumento Where Registro = " + MSqlStr(TxtRegistro)
    Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
    If Not (TblCartDocumento.EOF) Then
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
        JaBaixadoOk = False
        If Not (TblCartDocumento.EOF) Then
            If Not (IsNull(TblCartDocumento("Pagamento"))) Then
                JaBaixadoOk = True
                Limpa_Campos
                Ler_Tabela
                If Opcao <> "A" Then
                    MsgBox "Documento já Baixado", vbCritical, "Atenção ..."
                    Especie = TxtEspecie
                    Limpa_Campos
                    TxtEspecie = Especie
                    TxtEmpresa = TblWorkEmp("Empresa")
                    TxtEspecie.SetFocus
                    Exit Sub
                End If
                Msg = MsgBox("Documento já Baixado" + Chr(13) + Chr(13) + "Fazer alteração da baixa ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
                If Msg = vbNo Then
                    Especie = TxtEspecie
                    Limpa_Campos
                    TxtEspecie = Especie
                    TxtEmpresa = TblWorkEmp("Empresa")
                    TxtEspecie.SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            Especie = TxtEspecie
            Limpa_Campos
            TxtEspecie = Especie
            TxtEmpresa = TblWorkEmp("Empresa")
            TxtEspecie.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "I" And TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid  - F[10]-Documento"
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
    If KeyCode = vbKeyF10 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridCartDocumento.Show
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
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEspecie_GotFocus()
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEspecie_LostFocus()
    TxtEspecie.BackColor = &H80000005
    If TxtEspecie <> "" Then
        DescricaoEspecie
        If EspeciePadrao = "" Then EspeciePadrao = TxtEspecie
    End If
End Sub
Private Sub DescricaoEspecie()
    SQL = "SELECT * FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtEspecie)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Especie de Documento não cadastrado", vbExclamation, "Atenção !!!"
        TxtEspecie.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtParcial_GotFocus()
    TxtParcial.SelStart = 0
    TxtParcial.SelLength = Len(TxtParcial)
    TxtParcial.BackColor = &H80000016
End Sub
Private Sub TxtParcial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtParcial_KeyPress(KeyAscii As Integer)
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
Private Sub TxtParcial_LostFocus()
    TxtParcial.BackColor = &H80000005
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
    MensStatusBar "[F1]-Grid"
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridCartDocumento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDocumento_LostFocus()
    MensStatusBar ""
    If TxtDocumento = "" Then Exit Sub
    TxtDocumento.BackColor = &H80000005
    If Len(TxtDocumento) <> 0 Then
        MascTip = "######-##": MascCpo = TxtDocumento: Mascara: TxtDocumento = MascRet
        TestaExistencia
    End If
End Sub
Private Sub TestaExistencia()
    If Opcao = "I" Then
        If TxtEmpresa <> "" And TxtEspecie <> "" And TxtDocumento <> "" Then
            SQL = "SELECT Registro FROM CartDocumento "
            SQL = SQL + "WHERE "
            SQL = SQL + "Empresa = " + MSqlStr(TxtEmpresa)
            SQL = SQL + "AND "
            SQL = SQL + "Especie = " + MSqlStr(TxtEspecie)
            SQL = SQL + "AND "
            SQL = SQL + "Documento = " + MSqlStr(TxtDocumento)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox "Documento já Cadastrado no" + Chr(13) + "REGISTRO : " + TblCons("Registro"), vbCritical, "Atenção !!!"
                Especie = TxtEspecie
                Limpa_Campos
                TxtEspecie = Especie
                TxtEmpresa = TblWorkEmp("Empresa")
                TxtEspecie.SetFocus
            End If
            Set TblCons = Nothing
        End If
    End If
    If Opcao = "A" Then
        If TxtEspecie <> "" And TxtDocumento <> "" Then
            SQL = "SELECT Registro FROM CartDocumento "
            SQL = SQL + "WHERE "
            SQL = SQL + "Empresa = " + MSqlStr(TxtEmpresa)
            SQL = SQL + "AND "
            SQL = SQL + "Especie = " + MSqlStr(TxtEspecie)
            SQL = SQL + "AND "
            SQL = SQL + "Documento = " + MSqlStr(TxtDocumento)
            SQL = SQL + "AND "
            SQL = SQL + "(Parcial IS NULL "
            SQL = SQL + "OR "
            SQL = SQL + "Parcial = " + AspTip + "00" + AspTip + ")"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Documento não cadastrado !!!", vbCritical, "Atenção !!!"
                Especie = TxtEspecie
                Limpa_Campos
                TxtEspecie = Especie
                TxtEmpresa = TblWorkEmp("Empresa")
                TxtEspecie.SetFocus
            Else
                TxtRegistro = TblCons("Registro")
                TxtRegistro.SetFocus
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub TxtDevedor_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDevedor.SelStart = 0
    TxtDevedor.SelLength = Len(TxtDevedor)
    TxtDevedor.BackColor = &H80000016
End Sub
Private Sub TxtDevedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDevedor = ""
        FocoPoint = True
        Set Foco = Me.TxtDevedor
        FrmGridCadDestinatario.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDevedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDevedor_LostFocus()
    TxtDevedor.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDevedor) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDevedor: Mascara: TxtDevedor = MascRet
        DescricaoDevedor
    End If
End Sub
Private Sub DescricaoDevedor()
    On Error Resume Next
    SQL = "SELECT * FROM CadDestinatario WHERE Codigo = " + AspTip + TxtDevedor + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDevedorDescricao.Caption = TblCons("Nome")
    Else
        LblDevedorDescricao.Caption = ""
        If TxtDevedor <> "" Then
            MsgBox "Devedor Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtDevedor.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEmissao_GotFocus()
    If Opcao = "I" And (TxtEmissao = "" Or Val(TxtEmissao) = 0) Then
        TxtEmissao = CStr(TblWorkEmp("Data"))
    End If
    TxtEmissao.SelStart = 0
    TxtEmissao.SelLength = Len(TxtEmissao)
    TxtEmissao.BackColor = &H80000016
End Sub
Private Sub TxtEmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmissao_LostFocus()
    TxtEmissao.BackColor = &H80000005
    If Len(TxtEmissao) <> 0 Then
        Set Foco = Me.TxtEmissao
        MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara: TxtEmissao = MascRet
    End If
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
    End If
End Sub
Private Sub TxtTipoEntrada_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoEntrada.SelStart = 0
    TxtTipoEntrada.SelLength = Len(TxtTipoEntrada)
    TxtTipoEntrada.BackColor = &H80000016
End Sub
Private Sub TxtTipoEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoEntrada = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoEntrada
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoEntrada_LostFocus()
    TxtTipoEntrada.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoEntrada) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoEntrada: Mascara: TxtTipoEntrada = MascRet
        DescricaoTipoEntrada
    End If
End Sub
Private Sub DescricaoTipoEntrada()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoEntrada + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoEntradaDescricao.Caption = TblCons("Nome")
    Else
        LblTipoEntradaDescricao.Caption = ""
        If TxtTipoEntrada <> "" Then
            MsgBox "TipoEntrada Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoEntrada.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoRecebimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoRecebimento.SelStart = 0
    TxtTipoRecebimento.SelLength = Len(TxtTipoRecebimento)
    TxtTipoRecebimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoRecebimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoRecebimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoRecebimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoRecebimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoRecebimento_LostFocus()
    TxtTipoRecebimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoRecebimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoRecebimento: Mascara: TxtTipoRecebimento = MascRet
        DescricaoTipoRecebimento
    End If
End Sub
Private Sub DescricaoTipoRecebimento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoRecebimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoRecebimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoRecebimentoDescricao.Caption = ""
        If TxtTipoRecebimento <> "" Then
            MsgBox "TipoRecebimento Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoRecebimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBoleto_GotFocus()
    TxtBoleto.SelStart = 0
    TxtBoleto.SelLength = Len(TxtBoleto)
    TxtBoleto.BackColor = &H80000016
End Sub
Private Sub TxtBoleto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBoleto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBoleto_LostFocus()
    TxtBoleto.BackColor = &H80000005
End Sub
Private Sub TxtLimiteDesconto_GotFocus()
    If Opcao = "I" And (TxtLimiteDesconto = "" Or Val(TxtLimiteDesconto) = 0) Then
        TxtLimiteDesconto = CStr(TblWorkEmp("Data"))
    End If
    TxtLimiteDesconto.SelStart = 0
    TxtLimiteDesconto.SelLength = Len(TxtLimiteDesconto)
    TxtLimiteDesconto.BackColor = &H80000016
End Sub
Private Sub TxtLimiteDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLimiteDesconto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLimiteDesconto_LostFocus()
    TxtLimiteDesconto.BackColor = &H80000005
    If Len(TxtLimiteDesconto) <> 0 Then
        Set Foco = Me.TxtLimiteDesconto
        MascTip = "##/##/####": MascCpo = TxtLimiteDesconto: Mascara: TxtLimiteDesconto = MascRet
    End If
End Sub
Private Sub TxtDescontoConcedido_GotFocus()
    TxtDescontoConcedido.SelStart = 0
    TxtDescontoConcedido.SelLength = Len(TxtDescontoConcedido)
    TxtDescontoConcedido.BackColor = &H80000016
End Sub
Private Sub TxtDescontoConcedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescontoConcedido_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescontoConcedido_LostFocus()
    TxtDescontoConcedido.BackColor = &H80000005
    If Len(TxtDescontoConcedido) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDescontoConcedido: Mascara: TxtDescontoConcedido = MascRet
    End If
End Sub
Private Sub TxtVencimento_GotFocus()
    If Opcao = "I" And (TxtVencimento = "" Or Val(TxtVencimento) = 0) Then
        TxtVencimento = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimento.SelStart = 0
    TxtVencimento.SelLength = Len(TxtVencimento)
    TxtVencimento.BackColor = &H80000016
End Sub
Private Sub TxtVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVencimento_LostFocus()
    TxtVencimento.BackColor = &H80000005
    If Len(TxtVencimento) <> 0 Then
        Set Foco = Me.TxtVencimento
        MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara: TxtVencimento = MascRet
    End If
End Sub
Private Sub TxtPagamento_GotFocus()
    If (TxtPagamento = "" Or Val(TxtPagamento) = 0) Then
        TxtPagamento = CStr(TblWorkEmp("Data"))
    End If
    TxtPagamento.SelStart = 0
    TxtPagamento.SelLength = Len(TxtPagamento)
    TxtPagamento.BackColor = &H80000016
End Sub
Private Sub TxtPagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPagamento_LostFocus()
    TxtPagamento.BackColor = &H80000005
    If Len(TxtPagamento) <> 0 Then
        Set Foco = Me.TxtPagamento
        MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara: TxtPagamento = MascRet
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAssociado_LostFocus()
    TxtAssociado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
End Sub
Private Sub DescricaoAssociado()
    On Error Resume Next
    SQL = "SELECT * FROM CadAssociado WHERE Codigo = " + AspTip + TxtAssociado + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
    Else
        LblAssociadoDescricao.Caption = ""
        If TxtAssociado <> "" Then
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLocal_GotFocus()
    On Error Resume Next
    If TxtRegistro = "" Then
        TxtRegistro.SetFocus
        Exit Sub
    End If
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
        Transfer = TblWorkEmp("Empresa")
        FrmGridCadLocCobranca.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLocal_LostFocus()
    TxtLocal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        MascTip = "##": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        DescricaoLocal
    End If
End Sub
Private Sub DescricaoLocal()
    SQL = " SELECT * FROM CadLocCobranca" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtLocal) + Chr(13)
    SQL = SQL + " AND   (" + Chr(13)
    SQL = SQL + "         Banco IN (SELECT Codigo FROM CadBanco " + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa")) + ")"
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         Banco =  '000'" + Chr(13)
    SQL = SQL + "        )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblLocalDescricao.Caption = TblCons("Nome")
        TxtTipoRecebimento = TblCons("TipoRecebimento")
        DescricaoTipoRecebimento
    Else
        LblLocalDescricao.Caption = ""
        If TxtLocal <> "" Then
            MsgBox "LOCAL NÃO CADASTRADO OU VINCULADO A EMPRESA", vbExclamation, "Atenção !!!"
            TxtLocal.SelStart = 0
            TxtLocal.SelLength = Len(TxtLocal)
            TxtLocal.BackColor = &H80000016
            TxtLocal.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtValorPago_GotFocus()
    If TxtDocumento <> "" Then
        If ChkJurDesc.Value = 0 Then
            TxtValorPago = TxtValor
        Else
            TxtValorPago = CalcularJurDesc(TxtValor, TxtVencimento, TblWorkEmp("Data"), TxtEspecie)
        End If
        TxtValorJuros = ""
        TxtValorDescontos = ""
    End If
    If TxtEspecie = "CC" Then TxtValorPago = PFormat(MVal(TxtValorPago) - MVal(TxtDescontoConcedido), "999999999999#,##")
    TxtValorPago.SelStart = 0
    TxtValorPago.SelLength = Len(TxtValorPago)
    TxtValorPago.BackColor = &H80000016
End Sub
Private Sub TxtValorPago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorPago_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorPago_LostFocus()
    Dim Desconto As Double
    Dim Juros As Double
    TxtValorPago.BackColor = &H80000005
    ParcialOk = False
    LblValorPago = "&Valor  :"
    LblValorDescontos = "&Desconto : "
    If Len(TxtValorPago) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorPago: Mascara: TxtValorPago = MascRet
        If MVal(TxtValorPago) = 0 Then
            Ms = "VALOR DO RECEBIDO ESTÁ ZERADO" + Chr(13) + Chr(13)
            Ms = Ms + "        TRANSFORMARÁ ESTE Documento EM DEVOLUÇÃO ??? "
            Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbYes Then
                TxtEspecie = "DD"
                DescricaoEspecie
            End If
        End If
        If TxtEspecie <> "DD" Then
            If MVal(TxtValorPago) > MVal(TxtValor) Then
                Juros = (Int(MVal(TxtValorPago) * 100 + 0.5) - Int(MVal(TxtValor) * 100 + 0.5)) / 100
                MascTip = "999999999999#,##": MascCpo = Juros: Mascara: TxtValorJuros = MascRet
            End If
            If MVal(TxtValorPago) < MVal(TxtValor) Then
                Desconto = (Int(MVal(TxtValor) * 100 + 0.5) - Int(MVal(TxtValorPago) * 100 + 0.5)) / 100
                Saldo = (Int(MVal(TxtValor) * 100 + 0.5) - Int(MVal(TxtValorPago) * 100 + 0.5)) / 100
                MascTip = "999999999999#,##": MascCpo = Desconto: Mascara: TxtValorDescontos = MascRet
                Ms = "VALOR DA BAIXA É INFERIOR AO VALOR DO Documento" + Chr(13) + Chr(13)
                Ms = Ms + "   VR.DA BAIXA :" + TxtValorPago
                MascTip = "999999999999#,##": MascCpo = Saldo: Mascara
                Ms = Ms + "  VR.DO SALDO  :" + MascRet + Chr(13) + Chr(13)
                Ms = Ms + "                FARÁ RECEBIMENTO PARCIAL ??? "
                Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
                If Msg = vbYes Then
                    SQL = " SELECT Max(Parcial) AS Parcial FROM CartDocumento "
                    SQL = SQL + " WHERE "
                    SQL = SQL + "Empresa = " + MSqlStr(TxtEmpresa)
                    SQL = SQL + "AND "
                    SQL = SQL + "Especie = " + MSqlStr(TxtEspecie)
                    SQL = SQL + "AND "
                    SQL = SQL + "Documento = " + MSqlStr(TxtDocumento)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If IsNull(TblCons("Parcial")) Then
                        TxtParcial = 1
                    Else
                        TxtParcial = Val(Trim(TblCons("Parcial"))) + 1
                    End If
                    MascTip = "##": MascCpo = TxtParcial: Mascara: TxtParcial = MascRet
                    '************************************************************************************************************
                    ParcialOk = True
                    LblValorPago = "&Parcial :"
                    LblValorDescontos = "&Saldo   :"
                End If
            End If
        End If
    End If
End Sub
Private Sub TxtValorJuros_GotFocus()
    TxtValorJuros.SelStart = 0
    TxtValorJuros.SelLength = Len(TxtValorJuros)
    TxtValorJuros.BackColor = &H80000016
End Sub
Private Sub TxtValorJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorJuros_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorJuros_LostFocus()
    TxtValorJuros.BackColor = &H80000005
    If Len(TxtValorJuros) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorJuros: Mascara: TxtValorJuros = MascRet
    End If
End Sub
Private Sub TxtValorDescontos_GotFocus()
    TxtValorDescontos.SelStart = 0
    TxtValorDescontos.SelLength = Len(TxtValorDescontos)
    TxtValorDescontos.BackColor = &H80000016
End Sub
Private Sub TxtValorDescontos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorDescontos_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorDescontos_LostFocus()
    TxtValorDescontos.BackColor = &H80000005
    If Len(TxtValorDescontos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorDescontos: Mascara: TxtValorDescontos = MascRet
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtPedido_GotFocus()
    TxtPedido.SelStart = 0
    TxtPedido.SelLength = Len(TxtPedido)
    TxtPedido.BackColor = &H80000016
End Sub
Private Sub TxtPedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPedido_LostFocus()
    TxtPedido.BackColor = &H80000005
End Sub
Private Sub TxtBarra_GotFocus()
    If Opcao = "B" Then
        TxtBarraLote = TxtAltLote
    End If
    TxtBarra.SelStart = 0
    TxtBarra.SelLength = Len(TxtBarra)
    TxtBarra.BackColor = &H80000016
End Sub
Private Sub TxtBarra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then
        If Opcao = "B" Then
            TxtVlrdesconto.Enabled = True
            TxtVlrdesconto.SetFocus
        Else
            SendKeys "{TAB}"
        End If
    End If
End Sub
Private Sub TxtBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "B" Then
            TxtVlrdesconto.Enabled = True
            TxtVlrdesconto.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarra_LostFocus()
    TxtBarra.BackColor = &H80000005
    If TxtBarra = "" Then Exit Sub
    BarraAnt = TxtBarra
    If TxtValor = "" Then
        TxtValor.SetFocus
        Exit Sub
    End If
    If TxtVencimento = "" Then
        TxtVencimento.SetFocus
        Exit Sub
    End If
    If Len(Trim(TxtBarra)) <> 44 Then
        TxtBarra = Left(TxtBarra + String(47, "0"), 47)
        Barra = ""
        Barra = Barra + Mid(TxtBarra, 1, 3)                             ' Banco
        Barra = Barra + Mid(TxtBarra, 4, 1)                             ' Moeda
        Barra = Barra + Mid(TxtBarra, 33, 1)                            ' Dac
        'Fator = CDate(Format(CDate(TxtVencimento), "DD/MM/YYYY")) - CDate(Format(CDate("07/10/1997"), "DD/MM/YYYY"))
        '***************************************** MASCTIP = "": MASCCPO = FATOR: MASCARA ***************************************
        'BARRA = BARRA + MascRet                                         ' Fator
        '***************************************** MASCTIP = "": MASCCPO = TXTVALOR: MASCARA ************************************
        'BARRA = BARRA + MascRet                                         ' Valor
        Barra = Barra + Mid(TxtBarra, 34, 4)                            ' Fator
        Barra = Barra + Mid(TxtBarra, 38, 10)                           ' Valor
        Barra = Barra + Mid(TxtBarra, 5, 4)                             ' Agencia
        Barra = Barra + Mid(TxtBarra, 9, 1) + Mid(TxtBarra, 11, 1)      ' Carteira
        Barra = Barra + Mid(TxtBarra, 12, 9) + Mid(TxtBarra, 22, 2)     ' Nosso Numero
        Barra = Barra + Mid(TxtBarra, 24, 8)                            ' Conta
        TxtBarra = Barra
    End If
    GoSub CalculaDac
    If Mid(TxtBarra, 5, 1) <> CStr(Dac) Then
        MsgBox "CODIGO DE BARRA ERRADO", vbCritical, "Atenção ..."
        TxtBarra = BarraAnt
        TxtBarra.SetFocus
        Exit Sub
    End If
    Valor = Replace(TxtValor, ",", "")
    Valor = Replace(Valor, ".", "")
    '********************************************* NAO AJUSTAR MAIS QUANDO VALOR DO COD.BARRA ZERADO ****************************
    'If Val(Mid(TxtBarra, 10, 10)) = 0 Then
    '********************************************* MASCTIP = "": MASCCPO = VALOR: MASCARA ***************************************
    '   TxtBarra = Left(TxtBarra, 9) + MascRet + Mid(TxtBarra, 20)
    '   GoSub CalculaDac
    '   TxtBarra = Left(TxtBarra, 4) + CStr(Dac) + Mid(TxtBarra, 6)
    'End If
    If Val(Mid(TxtBarra, 10, 10)) <> 0 And Val(Mid(TxtBarra, 10, 10)) <> Val(Valor) Then
        Ms = "VALOR DO Documento NÃO CONFERE COM O CÓDIGO DE BARRA" + Chr(13) + Chr(13)
        Ms = Ms + "VR.DO Documento :" + TxtValor
        MascTip = "999999999999#,##": MascCpo = Val(Mid(TxtBarra, 10, 10)) / 100: Mascara
        Ms = Ms + "    VR.DO C.BARRA  :" + MascRet + Chr(13) + Chr(13)
        Ms = Ms + "                DESEJA AJUSTAR O Documento ??? "
        Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If Msg = vbYes Then
            TxtValor = MascRet
        End If
    End If
    If Val(Mid(TxtBarra, 6, 4)) = 0 Then
        Fator = CDate(TxtVencimento) - CDate("07/10/1997")
        MascTip = "####": MascCpo = Fator: Mascara
        TxtBarra = Left(TxtBarra, 5) + MascRet + Mid(TxtBarra, 10)
        GoSub CalculaDac
        TxtBarra = Left(TxtBarra, 4) + CStr(Dac) + Mid(TxtBarra, 6)
    End If
    VencFator = Format(CDate("07/10/1997") + Val(Mid(TxtBarra, 6, 4)), "DD/MM/YYYY")
    If VencFator <> TxtVencimento Then
        Ms = "VENCIMENTO  DO Documento NÃO CONFERE COM O CÓDIGO DE BARRA" + Chr(13) + Chr(13)
        Ms = Ms + "VENCIMENTO : " + TxtVencimento
        Ms = Ms + "    VENCIMENTO DO C.BARRA  :" + VencFator + Chr(13) + Chr(13)
        Ms = Ms + "                DESEJA AJUSTAR O Documento ??? "
        Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If Msg = vbYes Then
            TxtVencimento = VencFator
        End If
    End If
    Exit Sub
CalculaDac:
    MOD11 = "4329876543298765432987654329876543298765432"
    DACBR = Mid(TxtBarra, 1, 4) + Mid(TxtBarra, 6)
    Tot = 0
    For A = 1 To 43
        Mul = Val(Mid(DACBR, A, 1)) * Val(Mid(MOD11, A, 1))
        Tot = Tot + Mul
    Next A
    Resto = Tot - Int(Tot / 11) * 11
    Dac = 11 - Resto
    If Dac = 0 Or Dac = 1 Or Dac > 9 Then Dac = 1
    Return
End Sub
Private Sub TxtBarraLote_GotFocus()
    TxtBarraLote.SelStart = 0
    TxtBarraLote.SelLength = Len(TxtBarraLote)
    TxtBarraLote.BackColor = &H80000016
End Sub
Private Sub TxtBarraLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarraLote_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBarraLote_LostFocus()
    TxtBarraLote.BackColor = &H80000005
    If TxtDocumento <> "" Then
        MascTip = "######": MascCpo = TxtBarraLote: Mascara: TxtBarraLote = MascRet
    End If
End Sub
Private Sub TxtUsuario_GotFocus()
    If TxtUsuario = "" And TxtDocumento <> "" Then TxtUsuario = UsuarioOracle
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
Private Sub TxtRemessaBanco_GotFocus()
    TxtRemessaBanco.SelStart = 0
    TxtRemessaBanco.SelLength = Len(TxtRemessaBanco)
    TxtRemessaBanco.BackColor = &H80000016
End Sub
Private Sub TxtRemessaBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemessaBanco_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRemessaBanco_LostFocus()
    TxtRemessaBanco.BackColor = &H80000005
    If Len(TxtRemessaBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtRemessaBanco: Mascara: TxtRemessaBanco = MascRet
    End If
End Sub
Private Sub TxtRemessaAgencia_GotFocus()
    TxtRemessaAgencia.SelStart = 0
    TxtRemessaAgencia.SelLength = Len(TxtRemessaAgencia)
    TxtRemessaAgencia.BackColor = &H80000016
End Sub
Private Sub TxtRemessaAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemessaAgencia_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRemessaAgencia_LostFocus()
    TxtRemessaAgencia.BackColor = &H80000005
    If Len(TxtRemessaAgencia) <> 0 Then
        MascTip = "#######": MascCpo = TxtRemessaAgencia: Mascara: TxtRemessaAgencia = MascRet
    End If
End Sub
Private Sub TxtRemessaConta_GotFocus()
    TxtRemessaConta.SelStart = 0
    TxtRemessaConta.SelLength = Len(TxtRemessaConta)
    TxtRemessaConta.BackColor = &H80000016
End Sub
Private Sub TxtRemessaConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemessaConta_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRemessaConta_LostFocus()
    TxtRemessaConta.BackColor = &H80000005
    If Len(TxtRemessaConta) <> 0 Then
        MascTip = "######": MascCpo = TxtRemessaConta: Mascara: TxtRemessaConta = MascRet
    End If
End Sub
Private Sub TxtRemessaData_GotFocus()
    If Opcao = "I" And (TxtRemessaData = "" Or Val(TxtRemessaData) = 0) Then
        TxtRemessaData = CStr(TblWorkEmp("Data"))
    End If
    TxtRemessaData.SelStart = 0
    TxtRemessaData.SelLength = Len(TxtRemessaData)
    TxtRemessaData.BackColor = &H80000016
End Sub
Private Sub TxtRemessaData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemessaData_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRemessaData_LostFocus()
    TxtRemessaData.BackColor = &H80000005
    If Len(TxtRemessaData) <> 0 Then
        Set Foco = Me.TxtRemessaData
        MascTip = "##/##/####": MascCpo = TxtRemessaData: Mascara: TxtRemessaData = MascRet
    End If
End Sub
Private Sub TxtRetornoData_GotFocus()
    If Opcao = "I" And (TxtRetornoData = "" Or Val(TxtRetornoData) = 0) Then
        TxtRetornoData = CStr(TblWorkEmp("Data"))
    End If
    TxtRetornoData.SelStart = 0
    TxtRetornoData.SelLength = Len(TxtRetornoData)
    TxtRetornoData.BackColor = &H80000016
End Sub
Private Sub TxtRetornoData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRetornoData_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRetornoData_LostFocus()
    TxtRetornoData.BackColor = &H80000005
    If Len(TxtRetornoData) <> 0 Then
        Set Foco = Me.TxtRetornoData
        MascTip = "##/##/####": MascCpo = TxtRetornoData: Mascara: TxtRetornoData = MascRet
    End If
End Sub
Private Sub TxtNotasQuantidade_GotFocus()
    TxtNotasQuantidade.SelStart = 0
    TxtNotasQuantidade.SelLength = Len(TxtNotasQuantidade)
    TxtNotasQuantidade.BackColor = &H80000016
End Sub
Private Sub TxtNotasQuantidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNotasQuantidade_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNotasQuantidade_LostFocus()
    TxtNotasQuantidade.BackColor = &H80000005
    If Len(TxtNotasQuantidade) <> 0 Then
        MascTip = "99#": MascCpo = TxtNotasQuantidade: Mascara: TxtNotasQuantidade = MascRet
    End If
End Sub
Private Sub TxtNotasNumeracao_GotFocus()
    TxtNotasNumeracao.SelStart = 0
    TxtNotasNumeracao.SelLength = Len(TxtNotasNumeracao)
    TxtNotasNumeracao.BackColor = &H80000016
End Sub
Private Sub TxtNotasNumeracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNotasNumeracao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar:  Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNotasNumeracao_LostFocus()
    TxtNotasNumeracao.BackColor = &H80000005
End Sub
Private Sub TxtFinanceiroOk_DblClick()
    If Trim(TxtFinanceiroOk) = "" Then TxtFinanceiroOk = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtFinanceiroOk) = "X" Then TxtFinanceiroOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFinanceiroOk_GotFocus()
    TxtFinanceiroOk.SelStart = 0
    TxtFinanceiroOk.SelLength = Len(TxtFinanceiroOk)
    TxtFinanceiroOk.BackColor = &H80000016
End Sub
Private Sub TxtFinanceiroOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinanceiroOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFinanceiroOk_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinanceiroOk_LostFocus()
    TxtFinanceiroOk.BackColor = &H80000005
End Sub
Private Sub TxtPagarOk_DblClick()
    If Trim(TxtPagarOk) = "" Then TxtPagarOk = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtPagarOk) = "X" Then TxtPagarOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPagarOk_GotFocus()
    TxtPagarOk.SelStart = 0
    TxtPagarOk.SelLength = Len(TxtPagarOk)
    TxtPagarOk.BackColor = &H80000016
End Sub
Private Sub TxtPagarOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagarOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPagarOk_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagarOk_LostFocus()
    TxtPagarOk.BackColor = &H80000005
End Sub
Private Sub TxtRemessaOk_DblClick()
    If Trim(TxtRemessaOk) = "" Then TxtRemessaOk = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtRemessaOk) = "X" Then TxtRemessaOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtRemessaOk_GotFocus()
    TxtRemessaOk.SelStart = 0
    TxtRemessaOk.SelLength = Len(TxtRemessaOk)
    TxtRemessaOk.BackColor = &H80000016
End Sub
Private Sub TxtRemessaOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemessaOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii <> Asc("0") Then TxtRemessaOk_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRemessaOk_LostFocus()
    TxtRemessaOk.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
