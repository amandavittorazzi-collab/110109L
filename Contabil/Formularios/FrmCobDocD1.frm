VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCobDocD1 
   Caption         =   "Cadastro de Documentos em Cobrança - D1"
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
   Icon            =   "FrmCobDocD1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   400
      Width           =   11355
      Begin Threed.SSFrame FraLeitor 
         Height          =   795
         Left            =   300
         TabIndex        =   1
         Top             =   3960
         Width           =   8150
         _Version        =   65536
         _ExtentX        =   14376
         _ExtentY        =   1402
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
         Begin VB.TextBox TxtLeitor 
            Appearance      =   0  'Flat
            BackColor       =   &H000000C0&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   4320
            TabIndex        =   4
            Text            =   "<64101899<0180001175>201003175310Ç"
            Top             =   270
            Width           =   3700
         End
         Begin VB.Label Label11 
            BackColor       =   &H000000C0&
            Caption         =   "------------------------------------------------------------"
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
            Height          =   195
            Left            =   4320
            TabIndex        =   3
            Top             =   120
            Width           =   3700
         End
         Begin VB.Label Label12 
            BackColor       =   &H000000C0&
            Caption         =   "------------------------------------------------------------"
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
            Height          =   255
            Left            =   4320
            TabIndex        =   5
            Top             =   450
            Width           =   3700
         End
         Begin VB.Label LblLeitor 
            Alignment       =   2  'Center
            BackColor       =   &H000000C0&
            Caption         =   "PASSE O CHEQUE NO LEITOR"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   21.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   585
            Left            =   100
            TabIndex        =   2
            Top             =   120
            Width           =   4350
         End
      End
      Begin VB.TextBox TxtConta 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7110
         MaxLength       =   10
         TabIndex        =   29
         Top             =   1710
         Width           =   1290
      End
      Begin VB.TextBox TxtCheckout 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7980
         MaxLength       =   2
         TabIndex        =   43
         Top             =   2610
         Width           =   420
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1650
         MaxLength       =   10
         TabIndex        =   7
         ToolTipText     =   "F1-Somente CH"
         Top             =   510
         Width           =   1200
      End
      Begin VB.TextBox TxtLoja 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7920
         MaxLength       =   2
         TabIndex        =   9
         Top             =   510
         Width           =   420
      End
      Begin VB.TextBox TxtCartao 
         Height          =   285
         Left            =   1650
         MaxLength       =   7
         TabIndex        =   15
         Top             =   1110
         Width           =   840
      End
      Begin VB.TextBox TxtResponsavel 
         Height          =   285
         Left            =   1650
         MaxLength       =   7
         TabIndex        =   18
         Top             =   1410
         Width           =   840
      End
      Begin VB.TextBox TxtCnpjCpf 
         Height          =   285
         Left            =   1650
         MaxLength       =   18
         TabIndex        =   11
         Top             =   810
         Width           =   2160
      End
      Begin VB.TextBox TxtDocumento 
         Height          =   285
         Left            =   1650
         MaxLength       =   8
         TabIndex        =   21
         Top             =   1710
         Width           =   960
      End
      Begin VB.TextBox TxtEspecie 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3210
         MaxLength       =   2
         TabIndex        =   23
         Top             =   1710
         Width           =   420
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4200
         MaxLength       =   3
         TabIndex        =   25
         Top             =   1710
         Width           =   580
      End
      Begin VB.TextBox TxtAgencia 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5610
         MaxLength       =   7
         TabIndex        =   27
         Top             =   1710
         Width           =   840
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   4770
         MaxLength       =   30
         TabIndex        =   13
         Top             =   810
         Width           =   3600
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   285
         Left            =   1650
         MaxLength       =   30
         TabIndex        =   31
         Top             =   2010
         Width           =   3600
      End
      Begin VB.TextBox TxtEntrada 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1650
         MaxLength       =   10
         TabIndex        =   33
         Top             =   2310
         Width           =   1100
      End
      Begin VB.TextBox TxtEmissao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3570
         MaxLength       =   10
         TabIndex        =   35
         Top             =   2310
         Width           =   1100
      End
      Begin VB.TextBox TxtVencimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5430
         MaxLength       =   10
         TabIndex        =   37
         Top             =   2310
         Width           =   1100
      End
      Begin VB.TextBox TxtPagamento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7290
         MaxLength       =   10
         TabIndex        =   39
         Top             =   2280
         Width           =   1100
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   41
         Top             =   2610
         Width           =   1920
      End
      Begin VB.TextBox TxtCobrador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2055
         MaxLength       =   2
         TabIndex        =   45
         Top             =   3210
         Width           =   420
      End
      Begin VB.TextBox TxtAlinea 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2055
         MaxLength       =   2
         TabIndex        =   48
         Top             =   3510
         Width           =   420
      End
      Begin VB.TextBox TxtTransmitido 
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
         Left            =   10755
         MaxLength       =   1
         TabIndex        =   51
         Top             =   810
         Width           =   250
      End
      Begin VB.TextBox TxtRetransmitido 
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
         Left            =   10755
         MaxLength       =   1
         TabIndex        =   53
         Top             =   1110
         Width           =   250
      End
      Begin VB.TextBox TxtEfetivado 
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
         Left            =   10755
         MaxLength       =   1
         TabIndex        =   55
         Top             =   1740
         Width           =   250
      End
      Begin VB.TextBox TxtFinanceiro 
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
         Left            =   10755
         MaxLength       =   1
         TabIndex        =   57
         Top             =   1410
         Width           =   250
      End
      Begin VB.TextBox TxtAlterado 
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
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   9540
         MaxLength       =   10
         TabIndex        =   59
         Top             =   2190
         Width           =   1470
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   60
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
         TabIndex        =   61
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocD1.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   62
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocD1.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   63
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
         TabIndex        =   64
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocD1.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   65
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocD1.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   66
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCobDocD1.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5160
         TabIndex        =   67
         Top             =   5220
         Value           =   -1  'True
         Width           =   885
      End
      Begin VB.OptionButton OptCartao 
         Caption         =   "Cartão"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6030
         TabIndex        =   68
         Top             =   5220
         Width           =   765
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10800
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
      Begin VB.OptionButton OptNEfetivado 
         Caption         =   "Não Efetivados"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   9720
         TabIndex        =   71
         Top             =   5220
         Width           =   1455
      End
      Begin VB.OptionButton OptFinanceiro 
         Caption         =   "Não Conferidos "
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6840
         TabIndex        =   69
         Top             =   5220
         Width           =   1275
      End
      Begin VB.OptionButton OptCx 
         Caption         =   "Local 99-CxLoja"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   8220
         TabIndex        =   70
         Top             =   5220
         Width           =   1455
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   9360
         Top             =   120
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   15
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":4FD8
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":5300
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":5BDA
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":64B4
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":6D8E
               Key             =   ""
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocD1.frx":7668
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdPapeleta 
         Height          =   540
         Left            =   10410
         TabIndex        =   73
         ToolTipText     =   "Papeleta de Cobrança"
         Top             =   4140
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCobDocD1.frx":7982
      End
      Begin VB.Label Label2 
         Caption         =   "D1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   975
         Left            =   9570
         TabIndex        =   74
         Top             =   2790
         Width           =   1245
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "&Conta:"
         Height          =   195
         Left            =   6540
         TabIndex        =   28
         Top             =   1740
         Width           =   465
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Checkout :"
         Height          =   195
         Left            =   6750
         TabIndex        =   42
         Top             =   2670
         Width           =   780
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   195
         Left            =   500
         TabIndex        =   6
         Top             =   510
         Width           =   675
      End
      Begin VB.Label LblLoja 
         AutoSize        =   -1  'True
         Caption         =   "&Loja :"
         Height          =   195
         Left            =   7290
         TabIndex        =   8
         Top             =   510
         Width           =   390
      End
      Begin VB.Label LblCartao 
         AutoSize        =   -1  'True
         Caption         =   "&Cartão :"
         Height          =   195
         Left            =   500
         TabIndex        =   14
         Top             =   1110
         Width           =   555
      End
      Begin VB.Label LblCartaoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2490
         TabIndex        =   16
         Top             =   1110
         Width           =   5895
      End
      Begin VB.Label LblResponsável 
         AutoSize        =   -1  'True
         Caption         =   "&Responsável :"
         Height          =   195
         Left            =   500
         TabIndex        =   17
         Top             =   1410
         Width           =   1020
      End
      Begin VB.Label LblResponsavelDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2490
         TabIndex        =   19
         Top             =   1410
         Width           =   5895
      End
      Begin VB.Label LblCnpfCpf 
         AutoSize        =   -1  'True
         Caption         =   "&Cnpf/Cpf :"
         Height          =   195
         Left            =   500
         TabIndex        =   10
         Top             =   810
         Width           =   735
      End
      Begin VB.Label LblDocumento 
         AutoSize        =   -1  'True
         Caption         =   "&Documento :"
         Height          =   195
         Left            =   500
         TabIndex        =   20
         Top             =   1710
         Width           =   915
      End
      Begin VB.Label LblEspécie 
         AutoSize        =   -1  'True
         Caption         =   "&Esp :"
         Height          =   195
         Left            =   2805
         TabIndex        =   22
         Top             =   1740
         Width           =   360
      End
      Begin VB.Label LblBanco 
         AutoSize        =   -1  'True
         Caption         =   "&Bco :"
         Height          =   195
         Left            =   3780
         TabIndex        =   24
         Top             =   1740
         Width           =   375
      End
      Begin VB.Label LblAgência 
         AutoSize        =   -1  'True
         Caption         =   "&Agência :"
         Height          =   195
         Left            =   4860
         TabIndex        =   26
         Top             =   1740
         Width           =   675
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   195
         Left            =   4140
         TabIndex        =   12
         Top             =   840
         Width           =   510
      End
      Begin VB.Label LblObservação 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   195
         Left            =   500
         TabIndex        =   30
         Top             =   2010
         Width           =   960
      End
      Begin VB.Label LblEntrada 
         AutoSize        =   -1  'True
         Caption         =   "&Entrada :"
         Height          =   195
         Left            =   500
         TabIndex        =   32
         Top             =   2310
         Width           =   645
      End
      Begin VB.Label LblEmissão 
         AutoSize        =   -1  'True
         Caption         =   "&Emissão:"
         Height          =   195
         Left            =   2910
         TabIndex        =   34
         Top             =   2340
         Width           =   630
      End
      Begin VB.Label LblVencimento 
         AutoSize        =   -1  'True
         Caption         =   "&Vencto:"
         Height          =   195
         Left            =   4830
         TabIndex        =   36
         Top             =   2340
         Width           =   555
      End
      Begin VB.Label LblPagamento 
         AutoSize        =   -1  'True
         Caption         =   "&Pagto:"
         Height          =   195
         Left            =   6750
         TabIndex        =   38
         Top             =   2340
         Width           =   465
      End
      Begin VB.Label LblValor 
         AutoSize        =   -1  'True
         Caption         =   "&Valor :"
         Height          =   195
         Left            =   500
         TabIndex        =   40
         Top             =   2610
         Width           =   450
      End
      Begin VB.Label LblCobrador 
         AutoSize        =   -1  'True
         Caption         =   "&Local de Cobrança :"
         Height          =   195
         Left            =   500
         TabIndex        =   44
         Top             =   3240
         Width           =   1440
      End
      Begin VB.Label LblCobradorDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2520
         TabIndex        =   46
         Top             =   3210
         Width           =   5895
      End
      Begin VB.Label LblAlínea 
         AutoSize        =   -1  'True
         Caption         =   "&Alínea :"
         Height          =   195
         Left            =   500
         TabIndex        =   47
         Top             =   3540
         Width           =   555
      End
      Begin VB.Label LblAlineaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2520
         TabIndex        =   49
         Top             =   3510
         Width           =   5895
      End
      Begin VB.Label LblTransmitido 
         AutoSize        =   -1  'True
         Caption         =   "&Transmitido :"
         Height          =   195
         Left            =   8760
         TabIndex        =   50
         Top             =   810
         Width           =   900
      End
      Begin VB.Label LblRetransmitido 
         AutoSize        =   -1  'True
         Caption         =   "&Retransmitido :"
         Height          =   195
         Left            =   8760
         TabIndex        =   52
         Top             =   1110
         Width           =   1050
      End
      Begin VB.Label LblEfetivado 
         AutoSize        =   -1  'True
         Caption         =   "&Efetivado Matriz :"
         Height          =   195
         Left            =   8760
         TabIndex        =   54
         Top             =   1800
         Width           =   1230
      End
      Begin VB.Label LblFinanceiro 
         AutoSize        =   -1  'True
         Caption         =   "&Financeiro Conferido:"
         Height          =   195
         Left            =   8760
         TabIndex        =   56
         Top             =   1440
         Width           =   1500
      End
      Begin VB.Label LblAlterado 
         AutoSize        =   -1  'True
         Caption         =   "&Alterado:"
         Height          =   195
         Left            =   8760
         TabIndex        =   58
         Top             =   2220
         Width           =   630
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   72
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
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid--Somente D1"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdLeitor"
            Object.ToolTipText     =   "Alteração por  CMC7"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCobDocD1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ChaveDoc As String
Dim Opcao As String
Dim Registro As String
Dim TblCobDoc As Recordset
Dim TblCobDocAux As Recordset
Dim SemConta As Boolean
Dim Dba As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    FraLeitor.Visible = False
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    '****************************************************************************************************************************
    Me.Show
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    QtdBotao = "06"
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CobDocD1"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + QtdBotao + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + MSqlStr(UCase("CobDocD1"))
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CobDoc ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr(UCase("CobDocD1"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Alteração"
        Botao(2) = "Verificar"
        Botao(3) = "Consultar"
        Botao(4) = "Grid de Consulta"
        Botao(5) = "Listagens"
        Botao(6) = "Gera Lote CMC7"
        For A = 1 To QtdBotao
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(UCase("CobDocD1")) + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + AspTip + MascRet + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(QtdBotao, "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr(UCase("CobDocD1"))
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr(UCase("CobDocD1")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + UsuarioOracle + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    If Not (TblCons.EOF) Then
        If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False Else TlbOpcoes.Buttons(1).Visible = True
        If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False Else TlbOpcoes.Buttons(2).Visible = True
        If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False Else TlbOpcoes.Buttons(3).Visible = True
        If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(4).Visible = False Else TlbOpcoes.Buttons(4).Visible = True
        If Mid(TblCons("BotaoAcesso"), 5, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False Else TlbOpcoes.Buttons(5).Visible = True
        If Mid(TblCons("BotaoAcesso"), 6, 1) <> "X" Then TlbOpcoes.Buttons(7).Visible = False Else TlbOpcoes.Buttons(7).Visible = True
        TlbOpcoes.Buttons(9).Visible = True
    End If
    Set TblCons = Nothing
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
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
    OptCartao.Visible = False
    OptCx.Visible = False
    OptNEfetivado.Visible = False
    OptFinanceiro.Visible = False
    Limpa_Campos
    Desativa_Campos
    TxtFinanceiroLote = ""
    TxtFinanceiroLocal = ""
    LblFinanceiroLocal = ""
    TxtFinanceiroGTV = ""
    TxtFinanceiroVencimentoIni = ""
    TxtFinanceiroVencimentoFin = ""
    LblTotal = ""
    FraLeitor.Visible = False
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtLeitor.Enabled = True
    TxtRegistro.Enabled = True
    TxtCobrador.Enabled = True
    'TxtLoja.Enabled = True
    'TxtCartao.Enabled = True
    'TxtResponsavel.Enabled = True
    'TxtCnpjCpf.Enabled = True
    'TxtDocumento.Enabled = True
    TxtEspecie.Enabled = True
    'TxtBanco.Enabled = True
    'TxtAgencia.Enabled = True
    'TxtConta.Enabled = True
    'TxtNome.Enabled = True
    TxtObservacao.Enabled = True
    'TxtEntrada.Enabled = True
    'TxtEmissao.Enabled = True
    If Dba = True Then
       TxtVencimento.Enabled = True
    End If
    'TxtPagamento.Enabled = True
    'TxtValor.Enabled = True
    'TxtCheckout.Enabled = True
    TxtAlinea.Enabled = True
    'TxtEfetivado.Enabled = True
    'TxtFinanceiro.Enabled = True
    'TxtAlterado.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtLoja.Enabled = False
    TxtCartao.Enabled = False
    TxtResponsavel.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtDocumento.Enabled = False
    TxtEspecie.Enabled = False
    TxtBanco.Enabled = False
    TxtAgencia.Enabled = False
    TxtConta.Enabled = False
    TxtNome.Enabled = False
    TxtObservacao.Enabled = False
    TxtEntrada.Enabled = False
    TxtEmissao.Enabled = False
    TxtVencimento.Enabled = False
    TxtPagamento.Enabled = False
    TxtValor.Enabled = False
    TxtCheckout.Enabled = False
    TxtCobrador.Enabled = False
    TxtAlinea.Enabled = False
    TxtEfetivado.Enabled = False
    TxtFinanceiro.Enabled = False
    TxtAlterado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CobDoc WHERE Registro = " + AspTip + TblCobDoc("Registro") + AspTip
    Set TblCobDocAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCobDocAux("Registro"))) Then TxtRegistro = TblCobDocAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblCobDocAux("Loja"))) Then TxtLoja = TblCobDocAux("Loja") Else TxtLoja = ""
    If Not (IsNull(TblCobDocAux("Cartao"))) Then TxtCartao = TblCobDocAux("Cartao") Else TxtCartao = ""
    If Not (IsNull(TblCobDocAux("Responsavel"))) Then TxtResponsavel = TblCobDocAux("Responsavel") Else TxtResponsavel = ""
    If Not (IsNull(TblCobDocAux("CnpjCpf"))) Then TxtCnpjCpf = TblCobDocAux("CnpjCpf") Else TxtCnpjCpf = ""
    If Not (IsNull(TblCobDocAux("Documento"))) Then TxtDocumento = TblCobDocAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCobDocAux("Especie"))) Then TxtEspecie = TblCobDocAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCobDocAux("Banco"))) Then TxtBanco = TblCobDocAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCobDocAux("Agencia"))) Then TxtAgencia = TblCobDocAux("Agencia") Else TxtAgencia = ""
    If Not (IsNull(TblCobDocAux("Conta"))) Then TxtConta = TblCobDocAux("Conta") Else TxtConta = ""
    If Not (IsNull(TblCobDocAux("Nome"))) Then TxtNome = TblCobDocAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCobDocAux("Observacao"))) Then TxtObservacao = TblCobDocAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblCobDocAux("Entrada"))) Then TxtEntrada = TblCobDocAux("Entrada") Else TxtEntrada = ""
    If Not (IsNull(TblCobDocAux("Emissao"))) Then TxtEmissao = TblCobDocAux("Emissao") Else TxtEmissao = ""
    If Not (IsNull(TblCobDocAux("Vencimento"))) Then TxtVencimento = TblCobDocAux("Vencimento") Else TxtVencimento = ""
    If Not (IsNull(TblCobDocAux("Pagamento"))) Then TxtPagamento = TblCobDocAux("Pagamento") Else TxtPagamento = ""
    If Not (IsNull(TblCobDocAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocAux("Valor"): Mascara: TxtValor = MascRet
    If Not (IsNull(TblCobDocAux("Checkout"))) Then TxtCheckout = TblCobDocAux("Checkout") Else TxtCheckout = ""
    If Not (IsNull(TblCobDocAux("Cobrador"))) Then TxtCobrador = TblCobDocAux("Cobrador") Else TxtCobrador = ""
    If Not (IsNull(TblCobDocAux("Alinea"))) Then TxtAlinea = TblCobDocAux("Alinea") Else TxtAlinea = ""
    If Not (IsNull(TblCobDocAux("Efetivado"))) Then TxtEfetivado = TblCobDocAux("Efetivado") Else TxtEfetivado = ""
    If Not (IsNull(TblCobDocAux("Financeiro"))) Then TxtFinanceiro = TblCobDocAux("Financeiro") Else TxtFinanceiro = ""
    If Not (IsNull(TblCobDocAux("Alterado"))) Then TxtAlterado = TblCobDocAux("Alterado") Else TxtAlterado = ""
    DescricaoCartao
    DescricaoResponsavel
    DescricaoCobrador
    DescricaoAlinea
    Registro = TxtRegistro
    TxtPagamento.Locked = False
    If TxtEfetivado = "X" And EmpresaFixa <> "00" Then
        TxtPagamento.Locked = True
    End If
    If TxtEspecie = "CH" Then
        TxtEspecie = "D1"
        TxtAlinea = "11": DescricaoAlinea
        TxtPagamento = ""
    End If
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If (CaminhoCliente = "MIALICH") And TxtEspecie = "D1" Then
        SQL = "SELECT Tipo, Historico FROM CadCliente " + Chr(13)
        SQL = SQL + " WHERE Cartao=" + MSqlStr(TxtCartao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Tipo = TblCons("Tipo")
        If Not (IsNull(TblCons("Historico"))) Then
            Historico = TblCons("Historico")
        Else
            Historico = ""
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Historico = Left("TIPO ANT:" + Tipo + "/" + UsuarioOracle + " " + Historico + " ", 255)
        '************************************************************************************************************************
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " Historico = " + AspTip + Historico + AspTip + "," + Chr(13)
        SQL = SQL + " Tipo = " + AspTip + "00" + AspTip + "," + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + " UltimaAlteracao = " + MascRetSql + Chr(13)
        SQL = SQL + " WHERE Cartao=" + MSqlStr(TxtCartao)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Pagamento = NULL ," + Chr(13)
    SQL = SQL + " Liberacao = NULL " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Pagamento < Vencimento " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " PagamentoFlag <> " + MSqlStr("00000000")
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Efetivado IS NULL"
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Efetivado IS NULL"
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date) - 4): Mascara
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Alterado >= " + MascRetSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Especie = " + AspTip + "CH" + AspTip
    AbreTabela.SqlSELECT (SQL)
    If CDate(TxtVencimento) >= CDate(TblWorkEmp("Data")) Then
        SQL = "UPDATE CobDoc SET " + Chr(13)
        SQL = SQL + " Liberacao = NULL " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " PagamentoFlag = " + MSqlStr("00000000")
        AbreTabela.SqlSELECT (SQL)
    End If
    Msg = MsgBox("Deseja ZERAR AS datas de pagamento e liberação ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        SQL = "UPDATE CobDoc SET " + Chr(13)
        SQL = SQL + " Pagamento  = Null  ,"
        SQL = SQL + " Liberacao  = Null  ,"
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        SQL = SQL + " Entrada  = " + MascRetSql
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If Opcao = "X" Then
        '************************************************************************************************************************
        SQL = "UPDATE CobDoc SET " + Chr(13)
        SQL = SQL + " Cobrador = " + AspTip + "00" + AspTip + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE FROM CobDocLocal WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "M" Then
        SQL = "SELECT * FROM CobDocLocal WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            SQL = "INSERT INTO CobDocLocal("
            SQL = SQL + " Sequencial , " + Chr(13)
            SQL = SQL + " Registro , " + Chr(13)
            SQL = SQL + " Lote , " + Chr(13)
            SQL = SQL + " Envio , " + Chr(13)
            SQL = SQL + " Retirada, " + Chr(13)
            SQL = SQL + " GTV ) " + Chr(13)
            SQL = SQL + " VALUES( "
            SQL = SQL + AspTip + Mid(Time, 1, 2) + Mid(Time, 4, 2) + Mid(Time, 7, 2) + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
            SQL = SQL + AspTip + TxtFinanceiroLote + AspTip + ", " + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)
            SQL = SQL + "Null" + ", " + Chr(13)
            SQL = SQL + AspTip + TxtFinanceiroGTV + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE CobDoc SET " + Chr(13)
            MascTip = "##/##/####": MascCpo = TxtFinanceiroVencimentoFin: Mascara
            SQL = SQL + " Vencimento = " + MascRetSql + ", " + Chr(13)
            SQL = SQL + " Cobrador = " + AspTip + TxtFinanceiroLocal + AspTip + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        Else
            SQL = "UPDATE CobDocLocal SET " + Chr(13)
            SQL = SQL + " Lote = " + AspTip + TxtFinanceiroLote + AspTip + ", " + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " Envio = " + MascRetSql + ", " + Chr(13)
            SQL = SQL + " GTV = " + AspTip + TxtFinanceiroGTV + AspTip + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE CobDoc SET " + Chr(13)
            MascTip = "##/##/####": MascCpo = TxtFinanceiroVencimentoFin: Mascara
            SQL = SQL + " Vencimento = " + MascRetSql + ", " + Chr(13)
            SQL = SQL + " Cobrador = " + AspTip + TxtFinanceiroLocal + AspTip + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        LblTotal = CDbl(LblTotal) + CDbl(TxtValor)
        MascTip = "999999999.99#,##": MascCpo = LblTotal: Mascara: LblTotal = MascRet
        Screen.MousePointer = 0
        Exit Sub
    End If
    SQL = "SELECT CgcCpf FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Responsavel = TblCons("CgcCpf")
    Set TblCons = Nothing
    MascTip = "999999999999#.##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
    If Opcao = "I" Then
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        On Error GoTo 10
        IncOk = 0
10
        SQL = "SELECT * FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            IncOk = 1
            GoTo 10
        End If
        Set TblCons = Nothing
        ItemOk = 0
        SQL = "INSERT INTO CobDoc("
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Registro"
            ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Loja"
            ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Cartao"
            ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Responsavel"
            ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "CnpjCpf"
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "CnpjCpfResponsavel"
            ItemOk = 1
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Documento"
            ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Especie"
            ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Banco"
            ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Agencia"
            ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Conta"
            ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Nome"
            ItemOk = 1
        End If
        If TxtObservacao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Observacao"
            ItemOk = 1
        End If
        If TxtEntrada <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Entrada"
            ItemOk = 1
        End If
        If TxtEmissao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Emissao"
            ItemOk = 1
        End If
        If TxtVencimento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Vencimento"
            ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Pagamento"
            ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Valor"
            ItemOk = 1
        End If
        If TxtCheckout <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Checkout"
            ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Cobrador"
            ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Alinea"
            ItemOk = 1
        End If
        If TxtEfetivado <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Efetivado"
            ItemOk = 1
        End If
        If TxtFinanceiro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Financeiro"
            ItemOk = 1
        End If
        SQL = SQL + ", "
        SQL = SQL + "Lote"
        SQL = SQL + ", Alterado"
        SQL = SQL + ") "
        SQL = SQL + " VALUES( "
        ItemOk = 0
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtRegistro + AspTip: ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtLoja + AspTip: ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtCartao): ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtResponsavel + AspTip: ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtCnpjCpf + AspTip: ItemOk = 1
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + Responsavel + AspTip: ItemOk = 1
            Set TblCons = Nothing
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtDocumento): ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtEspecie): ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtBanco + AspTip: ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtAgencia + AspTip: ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtConta + AspTip: ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtNome + AspTip: ItemOk = 1
        End If
        If TxtObservacao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtObservacao + AspTip: ItemOk = 1
        End If
        If TxtEntrada <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtEmissao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtVencimento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtValor + AspTip: ItemOk = 1
        End If
        If TxtCheckout <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtCheckout + AspTip: ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtCobrador + AspTip: ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtAlinea + AspTip: ItemOk = 1
        End If
        If TxtEfetivado <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtEfetivado + AspTip: ItemOk = 1
        End If
        If TxtFinanceiro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtFinanceiro + AspTip: ItemOk = 1
        End If
        SQL = SQL + ", "
        SQL = SQL + AspTip + "00" + AspTip: ItemOk = 1
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
        SQL = SQL + ", " + MascRetSql
        SQL = SQL + ") "
        AbreTabela.SqlSELECT (SQL)
        If EmpresaFixa = "00" Then
            '********************************************************************************************************************
            '************************************* GERANDO CobDocINC ************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO CobDocInc (" + Chr(13)
            SQL = SQL + "Registro ," + Chr(13)
            SQL = SQL + "Usuario )" + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + AspTip + TxtRegistro + AspTip + " ," + Chr(13)
            SQL = SQL + AspTip + UsuarioOracle + AspTip + " )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        If IncOk = 1 Then
            MsgBox "Código Mudado ...", vbInformation, "Atenção !!!"
        End If
        On Error GoTo 0
    End If
    If Opcao = "E" Then
        SQL = "DELETE FROM CobDoc WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
    If Opcao = "A" Or Opcao = "L" Or Opcao = "C" Then
        SQL = "UPDATE CobDoc SET "
        ItemOk = 0
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Registro = " + MSqlStr(TxtRegistro): ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Loja = " + AspTip + TxtLoja + AspTip: ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cartao = " + MSqlStr(TxtCartao): ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Responsavel = " + AspTip + TxtResponsavel + AspTip: ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpf = " + MSqlStr(TxtCnpjCpf): ItemOk = 1
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpfResponsavel = " + AspTip + Responsavel + AspTip: ItemOk = 1
            Set TblCons = Nothing
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Documento = " + MSqlStr(TxtDocumento): ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Especie = " + MSqlStr(TxtEspecie): ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Banco = " + AspTip + TxtBanco + AspTip: ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Agencia = " + AspTip + TxtAgencia + AspTip: ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Conta = " + AspTip + TxtConta + AspTip: ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Nome = " + AspTip + TxtNome + AspTip: ItemOk = 1
        End If
        If TxtObservacao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Observacao = " + AspTip + TxtObservacao + AspTip: ItemOk = 1
        End If
        If Val(TxtEntrada) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara
            SQL = SQL + "Entrada = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtEmissao) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara
            SQL = SQL + "Emissao = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtVencimento) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara
            SQL = SQL + "Vencimento = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtPagamento) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + "Pagamento = " + MascRetSql: ItemOk = 1
        Else
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Pagamento = Null ": ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Valor = " + AspTip + TxtValor + AspTip: ItemOk = 1
        End If
        If TxtCheckout <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Checkout = " + AspTip + TxtCheckout + AspTip: ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cobrador = " + AspTip + TxtCobrador + AspTip: ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Alinea = " + AspTip + TxtAlinea + AspTip: ItemOk = 1
        End If
        If TxtEfetivado <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Efetivado = " + AspTip + TxtEfetivado + AspTip: ItemOk = 1
        End If
        If TxtFinanceiro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Financeiro = " + AspTip + TxtFinanceiro + AspTip: ItemOk = 1
        End If
        If Opcao = "L" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Lote = " + AspTip + TxtLote + AspTip: ItemOk = 1
        End If
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
        SQL = SQL + ", Alterado = " + MascRetSql
        SQL = SQL + " WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 1000
        On Error GoTo 0
    End If
    Screen.MousePointer = 0
    Exit Sub
1000
    Screen.MousePointer = 0
    Erro = Err.Description
    If Err.Number = -2147467259 Then
        Cpo1 = InStr(Erro, ".") + 1
        Cpot = InStr(Cpo1, Erro, "'") - Cpo1
        MsgBox "Campo " + Mid(Erro, Cpo1, Cpot) + " deve conter dados." + Chr(13) + Chr(13) + "NÃO Gravado  !!!", vbExclamation, "Atenção !!!"
    Else
        MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + CStr(Erro), vbExclamation
    End If
End Sub
Private Sub Limpa_Campos()
    TxtLeitor = ""
    TxtRegistro = ""
    TxtLeitor = ""
    TxtLoja = ""
    TxtCartao = ""
    TxtResponsavel = ""
    TxtCnpjCpf = ""
    TxtDocumento = ""
    TxtEspecie = ""
    TxtBanco = ""
    TxtAgencia = ""
    TxtConta = ""
    TxtNome = ""
    TxtObservacao = ""
    TxtEntrada = ""
    TxtEmissao = ""
    TxtVencimento = ""
    TxtPagamento = ""
    TxtValor = ""
    TxtCheckout = ""
    TxtCobrador = ""
    TxtAlinea = ""
    TxtEfetivado = ""
    TxtFinanceiro = ""
    TxtAlterado = ""
    LblCartaoDescricao.Caption = ""
    LblResponsavelDescricao.Caption = ""
    LblCobradorDescricao.Caption = ""
    LblAlineaDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtLoja = "" Then TxtLoja.SetFocus: Exit Sub
    If TxtCartao = "" Then TxtCartao.SetFocus: Exit Sub
    If TxtResponsavel = "" Then TxtResponsavel.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
    If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    If TxtAgencia = "" Then TxtAgencia.SetFocus: Exit Sub
    If TxtConta = "" Then TxtConta.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    If TxtEntrada = "" Then TxtEntrada.SetFocus: Exit Sub
    If TxtEmissao = "" Then TxtEmissao.SetFocus: Exit Sub
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    'If TxtPagamento = "" Then TxtPagamento.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    'If TxtCheckout = "" Then TxtCheckout.SetFocus: Exit Sub
    'If TxtCobrador = "" Then TxtCobrador.SetFocus: Exit Sub
    'If TxtAlinea = "" Then TxtAlinea.SetFocus: Exit Sub
    'If TxtEfetivado = "" Then TxtEfetivado.SetFocus: Exit Sub
    'If TxtFinanceiro = "" Then TxtFinanceiro.SetFocus: Exit Sub
    'If TxtAlterado = "" Then TxtAlterado.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        If Opcao <> "M" Or SemConta = True Then
            Gravar.SetFocus
        Else
            Gravar_Click
        End If
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdLeitor" Then
        FraLeitor.Visible = True
        Opcao = "L"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        TxtLeitor.Enabled = True
        Limpa_Campos
        TxtLeitor.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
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
        OptRegistro.Visible = True
        OptCartao.Visible = True
       'OptCx.Visible = True
        OptNEfetivado.Visible = True
        OptFinanceiro.Visible = True
        Navega.Visible = True
        OptNEfetivado.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmCobDocRel.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        Transfer = "Especie D1"
        FrmGridCobDoc.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdPapeleta_Click()
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobFichaD1.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.SelectionFormula = "{CobDoc.Registro} = " + Chr(34) + TxtRegistro + Chr(34)
    Imprimir.WindowTitle = "Emissão da Ficha de Cobrança D1"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    SQL = "SELECT Registro, Efetivado ,Loja ,Financeiro  FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    If EmpresaFixa <> "00" Then
        If OptFinanceiro.Value = True And TblCobDoc("Financeiro") = "X" Then
            Conf_Posiciona
            Proximo.SetFocus
            Exit Sub
        End If
        If TblCobDoc("Efetivado") = "X" Then
            MsgBox "JÁ EFETIVADO NA MATRIZ ...", vbExclamation, "Atenção !!!"
            OptRegistro_Click
            Proximo.SetFocus
            Exit Sub
            If TblCobDoc("Loja") = TblWorkEmp("Empresa") Then
                MsgBox "Documento NÃO pertence a sua Loja ...", vbCritical, "Atenção !!!"
                OptRegistro_Click
                Proximo.SetFocus
                Exit Sub
            End If
        End If
    End If
    If Val(TxtResponsavel) = 0 Then
        MsgBox "Obrigatório existir um cliente responsável", vbCritical, "Atenção !!!"
        TxtResponsavel.SetFocus
        Exit Sub
    End If
    If OptFinanceiro.Value = False Then
        Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    Else
        Msg = MsgBox("Deseja confirmar a conferencia dos valores desta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    End If
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
            If Not (TblCobDoc.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
        If OptFinanceiro.Value = True Then
            SQL = "UPDATE CobDoc SET "
            SQL = SQL + "Financeiro = " + MSqlStr("X")
            SQL = SQL + "WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Conf_Posiciona
        End If
        If OptCx.Value = True Then
            SQL = "UPDATE CobDoc SET "
            SQL = SQL + "Cobrador = " + AspTip + TxtLocal + AspTip + ", " + Chr(13)
            SQL = SQL + "Lote = " + AspTip + TxtLote + AspTip + Chr(13)
            SQL = SQL + "WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Cx_Posiciona
        End If
        If OptCx.Value = True Then
            SQL = "UPDATE CobDoc SET "
            SQL = SQL + "Cobrador = " + AspTip + "96" + AspTip
            SQL = SQL + "WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Proximo.SetFocus
            Exit Sub
        End If
    End If
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
    If Opcao = "B" Or Opcao = "M" Or Opcao = "L" Then
        Gravar.Enabled = False
        TxtLeitor.SetFocus
        Exit Sub
    End If
10
    Gravar.Enabled = False
    TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    On Error Resume Next
    TblCobDoc.MoveFirst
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
    If TblCobDoc.BOF Then Exit Sub
    TblCobDoc.MovePrevious
    If TblCobDoc.BOF Then Exit Sub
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
    If TblCobDoc.EOF Then Exit Sub
    TblCobDoc.MoveNext
    If TblCobDoc.EOF Then Exit Sub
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
    TblCobDoc.MoveLast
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
    TblCobDoc.MoveFirst
    TblCobDoc.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    If EmpresaFixa = "00" Then
        CmdAtualizar.Visible = True
    Else
        CmdAtualizar.Visible = False
    End If
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 1
    Navega.Max = TblCons("Registros") + 1
    Set TblCons = Nothing
    Navega.SelStart = 1
    SQL = "SELECT Registro FROM CobDoc"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql
    SQL = SQL + " ORDER BY Registro"
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    TblCobDoc.MoveFirst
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
Private Sub OptCartao_Click()
    If EmpresaFixa = "00" Then
        CmdAtualizar.Visible = True
    Else
        CmdAtualizar.Visible = False
    End If
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 1
    Navega.Max = TblCons("Registros") + 1
    Set TblCons = Nothing
    Navega.SelStart = 1
    SQL = "SELECT Registro FROM CobDoc "
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql
    SQL = SQL + " ORDER BY Cartao"
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    TblCobDoc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCartao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNEfetivado_Click()
    If EmpresaFixa = "00" Then
        CmdAtualizar.Visible = True
    Else
        CmdAtualizar.Visible = False
    End If
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Efetivado IS NULL "
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Registros") = 0 Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        Exit Sub
    End If
    Navega.Min = 1
    Navega.Max = TblCons("Registros")
    Set TblCons = Nothing
    Navega.SelStart = 1
    SQL = "SELECT Registro FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Efetivado IS NULL "
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    SQL = SQL + "ORDER BY "
    SQL = SQL + "EMISSAO , VENCIMENTO , CHECKOUT "
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    TblCobDoc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptNEfetivado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptFinanceiro_Click()
    CmdAtualizar.Visible = False
    Limpa_Campos
    TxtConfLoteIni = "00"
    TxtConfLoteFin = "99"
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    TxtConfVencimento = MascRet
    TxtConfCheckoutIni = "00"
    TxtConfCheckoutFin = "99"
    LblQtd = ""
    LblTot = ""
End Sub
Private Sub OptFinanceiro_DblClick()
    Limpa_Campos
    TxtConfLoteIni = "00"
    TxtConfLoteFin = "99"
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    TxtConfVencimento = MascRet
    TxtConfCheckoutIni = "00"
    TxtConfCheckoutFin = "99"
    LblQtd = ""
    LblTot = ""
    FraConferir.Visible = True
    FraCx.Visible = False
    TxtConfLoteIni.SetFocus
End Sub
Private Sub OptCx_Click()
    CmdAtualizar.Visible = False
    Limpa_Campos
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    TxtConfVencimento = MascRet
    TxtConfCheckoutIni = "00"
    TxtConfCheckoutFin = "99"
    LblQtd = ""
    LblTot = ""
    FraCx.Visible = True
    TxtCxLote.SetFocus
End Sub
Private Sub OptCx_DblClick()
    Limpa_Campos
    TxtConfVencimento = ""
    TxtConfCheckoutIni = "00"
    TxtConfCheckoutFin = "99"
    LblQtd = ""
    LblTot = ""
    FraCx.Visible = True
    TxtCxLote.SetFocus
End Sub
Private Sub TxtConfLoteIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConfLoteIni.SelStart = 0
    TxtConfLoteIni.SelLength = Len(TxtConfLoteIni)
    TxtConfLoteIni.BackColor = &H80000016
End Sub
Private Sub TxtConfLoteIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConfLoteIni_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConfLoteIni_LostFocus()
    TxtConfLoteIni.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConfLoteIni) <> 0 Then
        MascTip = "##": MascCpo = TxtConfLoteIni: Mascara: TxtConfLoteIni = MascRet
    End If
End Sub
Private Sub TxtConfLoteFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConfLoteFin.SelStart = 0
    TxtConfLoteFin.SelLength = Len(TxtConfLoteFin)
    TxtConfLoteFin.BackColor = &H80000016
End Sub
Private Sub TxtConfLoteFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConfLoteFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Financeiro_Filtro: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConfLoteFin_LostFocus()
    TxtConfLoteFin.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConfLoteFin) <> 0 Then
        MascTip = "##": MascCpo = TxtConfLoteFin: Mascara: TxtConfLoteFin = MascRet
    End If
End Sub
Private Sub TxtConfVencimento_GotFocus()
    TxtConfVencimento.SelStart = 0
    TxtConfVencimento.SelLength = Len(TxtConfVencimento)
    TxtConfVencimento.BackColor = &H80000016
End Sub
Private Sub TxtConfVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConfVencimento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConfVencimento_LostFocus()
    TxtConfVencimento.BackColor = &H80000005
    If Len(TxtConfVencimento) <> 0 Then
        'Set Foco = Me.TxtConfVencimento
        MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara: TxtConfVencimento = MascRet
    End If
End Sub
Private Sub TxtConfCheckoutIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConfCheckoutIni.SelStart = 0
    TxtConfCheckoutIni.SelLength = Len(TxtConfCheckoutIni)
    TxtConfCheckoutIni.BackColor = &H80000016
End Sub
Private Sub TxtConfCheckoutIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConfCheckoutIni_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConfCheckoutIni_LostFocus()
    TxtConfCheckoutIni.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConfCheckoutIni) <> 0 Then
        MascTip = "##": MascCpo = TxtConfCheckoutIni: Mascara: TxtConfCheckoutIni = MascRet
    End If
End Sub
Private Sub TxtConfCheckoutFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConfCheckoutFin.SelStart = 0
    TxtConfCheckoutFin.SelLength = Len(TxtConfCheckoutFin)
    TxtConfCheckoutFin.BackColor = &H80000016
End Sub
Private Sub TxtConfCheckoutFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConfCheckoutFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Financeiro_Filtro: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConfCheckoutFin_LostFocus()
    TxtConfCheckoutFin.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConfCheckoutFin) <> 0 Then
        MascTip = "##": MascCpo = TxtConfCheckoutFin: Mascara: TxtConfCheckoutFin = MascRet
    End If
End Sub
Private Sub Financeiro_Filtro()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Financeiro Is NULL " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Lote >= " + TxtConfLoteIni + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Lote <= " + TxtConfLoteFin + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento = " + MascRetSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Checkout >= " + TxtConfCheckoutIni + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Checkout <= " + TxtConfCheckoutFin + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Especie = " + AspTip + "CH" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MascTip = "9999999#": MascCpo = TblCons("Registros"): Mascara
    LblQtd = MascRet
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Sum(Valor) AS Total FROM CobDoc " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Financeiro Is NULL " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Entrada = " + MascRetSql + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Lote >= " + TxtConfLoteIni + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Lote <= " + TxtConfLoteFin + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento = " + MascRetSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Checkout >= " + TxtConfCheckoutIni + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Checkout <= " + TxtConfCheckoutFin + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Especie = " + AspTip + "CH" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("Total"))) Then
        MascTip = "9999999#,##": MascCpo = TblCons("Total"): Mascara
    Else
        MascTip = "9999999#,##": MascCpo = "0": Mascara
    End If
    LblTot = MascRet
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    If LblQtd <> 0 Then
        CmdConfOk.SetFocus
    Else
        TxtConfVencimento.SetFocus
    End If
End Sub
Private Sub CmdConfCancel_Click()
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub CmdConfVisualizar_Click()
    If Val(LblQtd) = 0 Then
        TxtConfVencimento.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocConf.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Documentos a serem Conferido"
    Imprimir.SelectionFormula = ""
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Especie} = " + Chr(34) + "CH" + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Pagamento})"
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Financeiro})"
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: DataEntr = MascRet
    DataVenc = "Date (" + Right(DataEntr, 4) + ", " + Mid(DataEntr, 4, 2) + ", " + Left(DataEntr, 2) + ") "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.ENTRADA} = " + DataVenc
    '****************************************************************************************************************************
    DataVenc = "Date (" + Right(TxtConfVencimento, 4) + ", " + Mid(TxtConfVencimento, 4, 2) + ", " + Left(TxtConfVencimento, 2) + ") "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.VENCIMENTO} = " + DataVenc
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Pagamento})"
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CobDoc.Loja} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Lote} IN " + Chr(34) + TxtConfLoteIni + Chr(34)
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " TO "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + Chr(34) + TxtConfLoteFin + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Checkout} IN " + Chr(34) + TxtConfCheckoutIni + Chr(34)
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " TO "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + Chr(34) + TxtConfCheckoutFin + Chr(34)
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub TxtCxLote_GotFocus()
    'qui tem que colcar o proximo lote
    TxtCxLote.SelStart = 0
    TxtCxLote.SelLength = Len(TxtCxLote)
    TxtCxLote.BackColor = &H80000016
End Sub
Private Sub TxtCxLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCxLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCxLote_LostFocus()
    TxtCxLote.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCxLote) <> 0 Then
        MascTip = "##": MascCpo = TxtCxLote: Mascara: TxtCxLote = MascRet
    End If
End Sub
Private Sub CmdCxCancel_Click()
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub CmdCxVisualizar_Click()
    If Val(LblQtd) = 0 Then
        TxtConfVencimento.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocConf.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Documentos a serem Conferido"
    Imprimir.SelectionFormula = ""
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Especie} = " + Chr(34) + "CH" + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Pagamento})"
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Financeiro} = " + Chr(34) + "X" + Chr(34)
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: DataEntr = MascRet
    DataVenc = "Date (" + Right(DataEntr, 4) + ", " + Mid(DataEntr, 4, 2) + ", " + Left(DataEntr, 2) + ") "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.ENTRADA} = " + DataVenc
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Pagamento})"
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CobDoc.Loja} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CobDoc.Cobrador} = " + Chr(34) + "99" + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Checkout} IN " + Chr(34) + TxtConfCheckoutIni + Chr(34)
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " TO "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + Chr(34) + TxtConfCheckoutFin + Chr(34)
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdConfOk_Click()
    If Val(LblQtd) = 0 Then
        TxtConfVencimento.SetFocus
        Exit Sub
    End If
    Msg = MsgBox("Deseja confirmar a conferencia dos valores desta consulta ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbNo Then OptFinanceiro_Click: Exit Sub
    Msg = MsgBox("Confirme a efetivação dos valores desta consulta ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        SQL = "UPDATE CobDoc SET "
        SQL = SQL + "Financeiro = " + MSqlStr("X")
        SQL = SQL + "WHERE "
        SQL = SQL + "Financeiro Is NULL "
        SQL = SQL + "AND "
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        SQL = SQL + "Entrada = " + MascRetSql
        MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara
        SQL = SQL + "AND "
        SQL = SQL + "Vencimento = " + MascRetSql
        SQL = SQL + "AND "
        SQL = SQL + "Checkout >= " + TxtConfCheckoutIni
        SQL = SQL + "AND "
        SQL = SQL + "Checkout <= " + TxtConfCheckoutFin
        SQL = SQL + "AND "
        SQL = SQL + "Especie = " + AspTip + "CH" + AspTip
        SQL = SQL + "AND "
        SQL = SQL + "Loja = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        OptFinanceiro_Click
        Exit Sub
    Else
        Conf_Posiciona
    End If
End Sub
Private Sub Conf_Posiciona()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Financeiro Is NULL "
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara
    SQL = SQL + "AND "
    SQL = SQL + "Vencimento = " + MascRetSql
    SQL = SQL + "AND "
    SQL = SQL + "Checkout >= " + TxtConfCheckoutIni
    SQL = SQL + "AND "
    SQL = SQL + "Checkout <= " + TxtConfCheckoutFin
    SQL = SQL + "AND "
    SQL = SQL + "Especie = " + AspTip + "CH" + AspTip
    SQL = SQL + "AND "
    SQL = SQL + "Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Registros") = 0 Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        TxtConfVencimento.SetFocus
        Exit Sub
    End If
    Navega.Min = 1
    Navega.Max = TblCons("Registros") + 1
    Set TblCons = Nothing
    SQL = "SELECT Registro FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Financeiro Is NULL "
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    MascTip = "##/##/####": MascCpo = TxtConfVencimento: Mascara
    SQL = SQL + "AND "
    SQL = SQL + "Vencimento = " + MascRetSql
    SQL = SQL + "AND "
    SQL = SQL + "Checkout >= " + TxtConfCheckoutIni
    SQL = SQL + "AND "
    SQL = SQL + "Checkout <= " + TxtConfCheckoutFin
    SQL = SQL + "AND "
    SQL = SQL + "Especie = " + AspTip + "CH" + AspTip
    SQL = SQL + "AND "
    SQL = SQL + "Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "ORDER BY "
    SQL = SQL + "Emissao , Vencimento , Checkout "
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    TblCobDoc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = Navega.Value - 1
    Proximo.SetFocus
End Sub
Private Sub Cx_Posiciona()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registros FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Financeiro = " + MSqlStr("X")
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    SQL = SQL + "AND "
    SQL = SQL + "Checkout >= " + TxtConfCheckoutIni
    SQL = SQL + "AND "
    SQL = SQL + "Checkout <= " + TxtConfCheckoutFin
    SQL = SQL + "AND "
    SQL = SQL + "Especie = " + AspTip + "CH" + AspTip
    SQL = SQL + "AND "
    SQL = SQL + "Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "AND "
    SQL = SQL + "Cobrador = " + AspTip + "99" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Registros") = 0 Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        TxtLote.SetFocus
        Exit Sub
    End If
    Navega.Min = 1
    Navega.Max = TblCons("Registros") + 1
    Set TblCons = Nothing
    SQL = "SELECT Registro FROM CobDoc "
    SQL = SQL + "WHERE "
    SQL = SQL + "Financeiro = " + MSqlStr("X")
    SQL = SQL + "AND "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Entrada = " + MascRetSql
    SQL = SQL + "AND "
    SQL = SQL + "Checkout >= " + TxtConfCheckoutIni
    SQL = SQL + "AND "
    SQL = SQL + "Checkout <= " + TxtConfCheckoutFin
    SQL = SQL + "AND "
    SQL = SQL + "Especie = " + AspTip + "CH" + AspTip
    SQL = SQL + "AND "
    SQL = SQL + "Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "AND "
    SQL = SQL + "Cobrador = " + AspTip + "99" + AspTip
    SQL = SQL + "ORDER BY "
    SQL = SQL + "Emissao , Vencimento , Checkout "
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    TblCobDoc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = Navega.Value - 1
    Proximo.SetFocus
End Sub
Private Sub OptFinanceiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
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
        Transfer = "Especie CH"
        FrmGridCobDoc.Show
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
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    SQL = "SELECT Registro, Efetivado ,Loja  FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND Especie = " + MSqlStr("CH")
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    If Not (TblCobDoc.EOF) Then
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Or Opcao = "L" Then
            If EmpresaFixa <> "00" Then
                If TblCobDoc("Efetivado") = "X" Then
                    MsgBox "JÁ EFETIVADO  ...", vbInformation, "Atenção !!!"
                    TxtRegistro.SetFocus
                    Exit Sub
                End If
                If TblCobDoc("Loja") <> TblWorkEmp("Empresa") Then
                    MsgBox "Documento NÃO pertence a sua Loja ...", vbCritical, "Atenção !!!"
                    TxtRegistro.SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Opcao = "X" Then
            SQL = "SELECT *  FROM CobDocLocal WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblConsLocal = AbreTabela.SqlSELECT(SQL)
            If TblConsLocal.EOF Then
                MsgBox "NÃO existe Lote para este registro ...", vbInformation, "Atenção !!!"
                TxtRegistro.SetFocus
                Exit Sub
            Else
                Ler_Tabela
                Ms = "Zerar a Remessa" + Chr(13) + Chr(13)
                Ms = Ms + "    LOTE:" + TblConsLocal("Lote") + Chr(13)
                Ms = Ms + "  GTV:" + TblConsLocal("Gtv") + Chr(13)
                Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
                If Msg = vbNo Then
                    Limpa_Campos
                    TxtRegistro.SetFocus
                    Exit Sub
                Else
                    Botao_Gravar
                    Exit Sub
                End If
            End If
        End If
        If Opcao = "A" Or Opcao = "L" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "X" Or Opcao = "L" Or Opcao = "E" Or Opcao = "V" Or Opcao = "B" Or Opcao = "M" Then
            MsgBox "DOCUMENTO NÃO CADASTRADO" + Chr(13) + "   OU NÃO É ESPECIE [D1]", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtLoja_GotFocus()
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    If Len(TxtLoja) <> 0 Then
        MascTip = "##": MascCpo = TxtLoja: Mascara: TxtLoja = MascRet
        If EmpresaFixa <> "00" Then
            If TxtLoja <> TblWorkEmp("Empresa") Then
                MsgBox "Obrigatório ser Loja  " + TblWorkEmp("Empresa"), vbCritical, "Atenção !!!"
                TxtLoja.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtCartao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCartao.SelStart = 0
    TxtCartao.SelLength = Len(TxtCartao)
    TxtCartao.BackColor = &H80000016
End Sub
Private Sub TxtCartao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartao = ""
        FocoPoint = True
        Set Foco = Me.TxtCartao
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCartao_LostFocus()
    TxtCartao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCartao) <> 0 Then
        MascTip = "#######": MascCpo = TxtCartao: Mascara: TxtCartao = MascRet
        DescricaoCartao
    End If
End Sub
Private Sub DescricaoCartao()
    On Error Resume Next
    If Val(TxtCartao) = 0 Then
        LblCartaoDescricao.Caption = "DOCUMENTO DE CLIENTE SEM CARTÃO"
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If TxtResponsavel = "" Then TxtResponsavel = TxtCartao
        LblResponsavelDescricao.Caption = TblCons("Nome")
        TxtCnpjCpf = TblCons("CgcCpf")
        TxtNome = TblCons("Nome")
        LblCartaoDescricao.Caption = TblCons("Nome")
    Else
        LblCartaoDescricao.Caption = ""
        If TxtCartao <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCartao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtResponsavel_GotFocus()
    If TxtResponsavel = "" Then TxtResponsavel = TxtCartao
    MensStatusBar "[F1]-Grid"
    TxtResponsavel.SelStart = 0
    TxtResponsavel.SelLength = Len(TxtResponsavel)
    TxtResponsavel.BackColor = &H80000016
End Sub
Private Sub TxtResponsavel_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtResponsavel = ""
        FocoPoint = True
        Set Foco = Me.TxtResponsavel
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtResponsavel_KeyPress(KeyAscii As Integer)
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
Private Sub TxtResponsavel_LostFocus()
    TxtResponsavel.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtResponsavel) <> 0 Then
        MascTip = "#######": MascCpo = TxtResponsavel: Mascara: TxtResponsavel = MascRet
        DescricaoResponsavel
    End If
End Sub
Private Sub DescricaoResponsavel()
    On Error Resume Next
    If (Opcao = "A" Or Opcao = "L") And TxtResponsavel <> "" And Val(TxtResponsavel) = 0 Then
        MsgBox "Obrigatório existir um cliente responsável", vbCritical, "Atenção !!!"
        TxtResponsavel.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblResponsavelDescricao.Caption = TblCons("Nome")
    Else
        LblResponsavelDescricao.Caption = ""
        If TxtResponsavel <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtResponsavel.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCnpjCpf = ""
        FocoPoint = True
        Set Foco = Me.TxtCnpjCpf
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCnpjCpf_LostFocus()
    If Len(TxtCnpjCpf) > 0 Then
        MascTip = "##############": MascCpo = TxtCnpjCpf: Mascara: TxtCnpjCpf = MascRet
        CgcCpo = ""
        For A = 1 To Len(TxtCnpjCpf)
            If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtCnpjCpf, A, 1)
            End If
        Next A
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        DescricaoCnpjCpf
    End If
    TxtCnpjCpf.BackColor = &H80000005
End Sub
Private Sub DescricaoCnpjCpf()
    SQL = "SELECT Cartao , Nome  FROM CadCliente WHERE CgcCpf = " + MSqlStr(TxtCnpjCpf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Cartao = TblCons("Cartao")
        TxtCartao = TblCons("Cartao")
        LblCartaoDescricao.Caption = TblCons("Nome")
    Else
        LblCartaoDescricao.Caption = ""
        Msg = MsgBox("Deseja que o mesmo seja incluido diretamente pelo sistema ???", vbQuestion + vbYesNo, "CLIENTE NÃO CADASTRADO !")
        If Msg = vbNo Then TxtCartao.SetFocus: Exit Sub
        '************************************************************************************************************************
        Cartao = PSqlRegSeq("CadCliente")
        '************************************************************************************************************************
        'INCLUINDO
        '************************************************************************************************************************
        SQL = "INSERT INTO CadCliente(" + Chr(13)
        SQL = SQL + "Cartao , " + Chr(13)
        SQL = SQL + "CgcCpf , " + Chr(13)
        SQL = SQL + "Cep , " + Chr(13)
        SQL = SQL + "Nome , " + Chr(13)
        SQL = SQL + "Loja , " + Chr(13)
        SQL = SQL + "Tipo , " + Chr(13)
        SQL = SQL + "Observacao , " + Chr(13)
        SQL = SQL + "Inclusao, " + Chr(13)
        SQL = SQL + "UltimaAlteracao) " + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        SQL = SQL + AspTip + Cartao + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + TxtCnpjCpf + AspTip + " ," + Chr(13)
        SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
        SQL = SQL + AspTip + "INCLUIDO DIRETAMENTE PELO SISTEMA" + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + TxtLoja + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + "00" + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + "INCLUIDO DIRETAMENTE PELO SISTEMA-" + UsuarioOracle + AspTip + " ," + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql + " ," + Chr(13)
        SQL = SQL + MascRetSql + " )" + Chr(13)
        SQL = Replace(SQL, "''", "'")
        AbreTabela.SqlSELECT (SQL)
        Cartao = Maior
        LblCartaoDescricao.Caption = "INCLUIDO DIRETAMENTE PELO SISTEMA"
        TxtCartao = Cartao
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If Len(TxtDocumento) <> 0 Then
        MascTip = "########": MascCpo = TxtDocumento: Mascara: TxtDocumento = MascRet
        TestaDuplo
    End If
    TxtDocumento.BackColor = &H80000005
End Sub
Private Sub TxtEspecie_GotFocus()
    If TxtEspecie = "D1" Then TxtEspecie = "D1"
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
    If TxtEspecie = "" Then Exit Sub
    On Error Resume Next
    If TxtEspecie <> "D1" Then TxtEspecie = "D1"
    SQL = "SELECT * FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtEspecie)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Tipo de Documento Não Cadastrado ...", vbExclamation, "Atenção !!!"
        TxtEspecie.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBanco_GotFocus()
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        TestaDuplo
        On Error Resume Next
        SQL = "SELECT * FROM CobBanco WHERE Codigo = " + AspTip + TxtBanco + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Banco Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtBanco.SetFocus
        End If
        Set TblCons = Nothing
        TestaDuplo
    End If
End Sub
Private Sub TxtAgencia_GotFocus()
    TxtAgencia.SelStart = 0
    TxtAgencia.SelLength = Len(TxtAgencia)
    TxtAgencia.BackColor = &H80000016
End Sub
Private Sub TxtAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgencia_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAgencia_LostFocus()
    TxtAgencia.BackColor = &H80000005
    If Len(TxtAgencia) <> 0 Then
        MascTip = "#######": MascCpo = TxtAgencia: Mascara: TxtAgencia = MascRet
        TestaDuplo
    End If
End Sub
Private Sub TxtConta_GotFocus()
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    If Len(TxtConta) <> 0 Then
        MascTip = "##########": MascCpo = TxtConta: Mascara: TxtConta = MascRet
        TestaDuplo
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
Private Sub TxtEntrada_GotFocus()
    TxtEntrada.SelStart = 0
    TxtEntrada.SelLength = Len(TxtEntrada)
    TxtEntrada.BackColor = &H80000016
End Sub
Private Sub TxtEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntrada_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEntrada_LostFocus()
    TxtEntrada.BackColor = &H80000005
    If Len(TxtEntrada) <> 0 Then
        Set Foco = Me.TxtEntrada
        MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara: TxtEntrada = MascRet
    End If
End Sub
Private Sub TxtEmissao_GotFocus()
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
    If KeyAscii = Asc("-") Then Exit Sub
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
Private Sub TxtCheckout_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCheckout.SelStart = 0
    TxtCheckout.SelLength = Len(TxtCheckout)
    TxtCheckout.BackColor = &H80000016
End Sub
Private Sub TxtCheckout_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCheckout_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCheckout_LostFocus()
    TxtCheckout.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCheckout) <> 0 Then
        MascTip = "##": MascCpo = TxtCheckout: Mascara: TxtCheckout = MascRet
    End If
End Sub
Private Sub TxtCobrador_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCobrador.SelStart = 0
    TxtCobrador.SelLength = Len(TxtCobrador)
    TxtCobrador.BackColor = &H80000016
End Sub
Private Sub TxtCobrador_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCobrador = ""
        FocoPoint = True
        Set Foco = Me.TxtCobrador
        FrmGridCobCobrador.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobrador_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCobrador_LostFocus()
    TxtCobrador.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCobrador) <> 0 Then
        MascTip = "##": MascCpo = TxtCobrador: Mascara: TxtCobrador = MascRet
        DescricaoCobrador
    End If
End Sub
Private Sub DescricaoCobrador()
    On Error Resume Next
    SQL = "SELECT * FROM CobCobrador WHERE Codigo = " + AspTip + TxtCobrador + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCobradorDescricao.Caption = TblCons("Nome")
    Else
        LblCobradorDescricao.Caption = ""
        If TxtCobrador <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCobrador.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAlinea_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAlinea.SelStart = 0
    TxtAlinea.SelLength = Len(TxtAlinea)
    TxtAlinea.BackColor = &H80000016
End Sub
Private Sub TxtAlinea_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAlinea = ""
        FocoPoint = True
        Set Foco = Me.TxtAlinea
        FrmGridCobAlinea.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAlinea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAlinea_LostFocus()
    TxtAlinea.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAlinea) <> 0 Then
        MascTip = "##": MascCpo = TxtAlinea: Mascara: TxtAlinea = MascRet
        DescricaoAlinea
    End If
End Sub
Private Sub DescricaoAlinea()
    On Error Resume Next
    SQL = "SELECT * FROM CobAlinea WHERE Codigo = " + AspTip + TxtAlinea + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAlineaDescricao.Caption = TblCons("Nome")
    Else
        LblAlineaDescricao.Caption = ""
        If TxtAlinea <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtAlinea.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEfetivado_DblClick()
    If Trim(TxtEfetivado) = "" Then TxtEfetivado = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEfetivado) = "X" Then TxtEfetivado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEfetivado_GotFocus()
    TxtEfetivado.SelStart = 0
    TxtEfetivado.SelLength = Len(TxtEfetivado)
    TxtEfetivado.BackColor = &H80000016
End Sub
Private Sub TxtEfetivado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEfetivado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEfetivado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEfetivado_LostFocus()
    TxtEfetivado.BackColor = &H80000005
End Sub
Private Sub TxtAlterado_GotFocus()
    If Opcao = "I" And (TxtAlterado = "" Or Val(TxtAlterado) = 0) Then
        TxtAlterado = CStr(TblWorkEmp("Data"))
    End If
    TxtAlterado.SelStart = 0
    TxtAlterado.SelLength = Len(TxtAlterado)
    TxtAlterado.BackColor = &H80000016
End Sub
Private Sub TxtAlterado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAlterado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAlterado_LostFocus()
    TxtAlterado.BackColor = &H80000005
    If Len(TxtAlterado) <> 0 Then
        Set Foco = Me.TxtAlterado
        MascTip = "##/##/####": MascCpo = TxtAlterado: Mascara: TxtAlterado = MascRet
    End If
End Sub
Private Sub TestaDuplo()
    If Opcao <> "I" Then Exit Sub
    If TxtDocumento = "" Then Exit Sub
    If TxtBanco = "" Then Exit Sub
    If TxtAgencia = "" Then Exit Sub
    If TxtConta = "" Then Exit Sub
    SQLDoc = "SELECT Registro , Nome FROM CobDoc" + Chr(13)
    SQLDoc = SQLDoc + " WHERE Documento =" + MSqlStr(TxtDocumento) + Chr(13)
    SQLDoc = SQLDoc + " AND Banco =" + AspTip + TxtBanco + AspTip + Chr(13)
    SQLDoc = SQLDoc + " AND Agencia =" + AspTip + TxtAgencia + AspTip + Chr(13)
    SQLDoc = SQLDoc + " AND Conta =" + AspTip + TxtConta + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "DOCUMENTO JÁ CADASTRADO " + Chr(13) + Chr(13) + "  REGISTRO  :  " + TblCons("Registro") + Chr(13) + TblCons("Nome"), vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        TxtDocumento.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub Excluir99()
    Me.Show
    SQL = "SELECT Registro,EMISSAO FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE"
    MascTip = "##/##/####": MascCpo = "01/01/1999": Mascara
    SQL = SQL + "  Emissao <=" + MascRetSql + Chr(13)
    SQL = SQL + " AND Especie  =" + AspTip + "CH" + AspTip
    SQL = SQL + " ORDER BY REGISTRO "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        Regs = TblCons("Registro")
        Me.Caption = Regs + " " + CStr(TblCons("Emissao"))
        '************************************************************************************************************************
        SQL = "DELETE CobDoc " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + "Registro = " + AspTip + Regs + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub TxtLote_GotFocus()
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: Emissao = MascRetSql
    SQL = "SELECT Max(Lote) AS  Lote FROM CobDoc"
    SQL = SQL + " WHERE  Emissao = " + Emissao
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        TxtLote = "01"
    Else
        If Not IsNull(TblCons("Lote")) Then
            TxtLote = TblCons("Lote")
        Else
            TxtLote = "01"
        End If
    End If
    Set TblCons = Nothing
    MensStatusBar "[F1]-Grid"
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        FraLote.Visible = False
        TxtLeitor.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtLote) <> 0 Then
        MascTip = "##": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub TxtLeitor_GotFocus()
    If Opcao = "L" Or Opcao = "B" Or Opcao = "M" Then Limpa_Campos: Desativa_Campos
    TxtLeitor.SelStart = 0
    TxtLeitor.SelLength = Len(TxtLeitor)
    TxtLeitor.BackColor = &HC0&
End Sub
Private Sub TxtLeitor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLeitor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        ValidarLeitura
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub ValidarLeitura()
    SemConta = False
    If Len(TxtLeitor) <> 0 Then
        Ok = True
        TxtLeitor = UCase(TxtLeitor)
        If Not (Mid(TxtLeitor, 1, 1) <> "<" Or Mid(TxtLeitor, 1, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 10, 1) <> "<" Or Mid(TxtLeitor, 10, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 21, 1) <> ">" Or Mid(TxtLeitor, 21, 1) <> "*") Then Ok = False
        If Not (Right(TxtLeitor, 1) = "Ç" Or Right(TxtLeitor, 1) = ":" Or Right(TxtLeitor, 1) = "*") Then Ok = False
        If Ok = False Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        Chave = Mid(TxtLeitor, 2, 7) + "0" + Mid(TxtLeitor, 26, 6) + "00"
        If Val(Chave) < 1999999999999# Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        TxtEspecie = "CH"
        TxtBanco = Mid(Chave, 1, 3)
        TxtAgencia = "000" + Mid(Chave, 4, 4)
        TxtConta = "000" + Mid(Chave, 10, 5)
        TxtDocumento = "00" + Mid(TxtLeitor, 14, 6)
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: Emissao = MascRetSql
        SQL = "SELECT Registro FROM CobDoc"
        SQL = SQL + " WHERE "
        SQL = SQL + " Banco =" + AspTip + TxtBanco + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Agencia =" + AspTip + TxtAgencia + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Documento =" + MSqlStr(TxtDocumento)
        SQL = SQL + " AND "
        SQL = SQL + " Conta LIKE " + AspTip + "%" + Trim(CStr(Val(TxtConta))) + "%" + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Especie =" + MSqlStr(TxtEspecie)
        If Opcao <> "M" Then
            SQL = SQL + " AND "
            SQL = SQL + " Emissao =" + Emissao
        End If
        Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
        If TblCobDoc.EOF Then
            Msg = MsgBox("NÃO Cadastrado ..." + Chr(13) + "Analisar sem a conta ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbYes Then
                SemConta = True
                Set TblCobDoc = Nothing
                SQL = "SELECT Registro FROM CobDoc"
                SQL = SQL + " WHERE "
                SQL = SQL + " Banco =" + AspTip + TxtBanco + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Agencia =" + AspTip + TxtAgencia + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Documento =" + MSqlStr(TxtDocumento)
                SQL = SQL + " AND "
                SQL = SQL + " Especie =" + MSqlStr(TxtEspecie)
                If Opcao <> "M" Then
                    SQL = SQL + " AND "
                    SQL = SQL + " Emissao =" + Emissao
                End If
                Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
                If TblCobDoc.EOF Then
                    MsgBox "NÃO Cadastrado ...", vbExclamation, "Atenção !!!"
                    TxtLeitor = ""
                    TxtLeitor.SetFocus
                    Exit Sub
                Else
                    TxtRegistro = TblCobDoc("Registro")
                    Set TblCobDoc = Nothing
                    SQL = "SELECT * FROM CobDoc"
                    SQL = SQL + " WHERE "
                    SQL = SQL + " Registro =" + AspTip + TxtRegistro + AspTip
                    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
                    Ativa_Campos
                    Ler_Tabela
                    If Opcao = "M" Then
                        If CDate(TxtVencimento) < CDate(TxtFinanceiroVencimentoIni) Or CDate(TxtVencimento) > CDate(TxtFinanceiroVencimentoFin) Then
                            Ms = "VALOR DO VENCIMENTO NÃO CONFERE COM O VENCIMENTO DO LOTE" + Chr(13) + Chr(13)
                            Ms = Ms + "DOCUMENTO : " + TxtVencimento + "   LOTE:" + TxtFinanceiroVencimentoFin + Chr(13) + Chr(13)
                            Ms = Ms + "Deseja AJUSTAR e permanecer neste Lote ???"
                            Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
                            If Msg = vbNo Then Exit Sub
                            TxtVencimento = TxtFinanceiroVencimentoFin
                        End If
                        SQL = "SELECT * FROM CobDocLocal"
                        SQL = SQL + " WHERE "
                        SQL = SQL + " Registro =" + AspTip + TxtRegistro + AspTip
                        Set TblCobDocLocal = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCobDocLocal.EOF) Then
                            Ms = "DOCUMENTO JÁ GRAVADO NO" + Chr(13) + Chr(13)
                            Ms = Ms + "LOTE : " + TblCobDocLocal("Lote") + "   GTV:" + TblCobDocLocal("Gtv") + Chr(13) + Chr(13)
                            Ms = Ms + "Deseja AJUSTAR e permanecer neste Lote ???"
                            Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
                            If Msg = vbNo Then Exit Sub
                        End If
                    End If
                    Botao_Gravar
                    Exit Sub
                End If
            End If
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        TxtRegistro = TblCobDoc("Registro")
        Set TblCobDoc = Nothing
        SQL = "SELECT * FROM CobDoc"
        SQL = SQL + " WHERE "
        SQL = SQL + " Registro =" + AspTip + TxtRegistro + AspTip
        Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
        Ativa_Campos
        Ler_Tabela
        If Opcao = "M" Then
            If CDate(TxtVencimento) < CDate(TxtFinanceiroVencimentoIni) Or CDate(TxtVencimento) > CDate(TxtFinanceiroVencimentoFin) Then
                Ms = "VALOR DO VENCIMENTO NÃO CONFERE COM O VENCIMENTO DO LOTE" + Chr(13) + Chr(13)
                Ms = Ms + "DOCUMENTO : " + TxtVencimento + "   LOTE:" + TxtFinanceiroVencimentoFin + Chr(13) + Chr(13)
                Ms = Ms + "Deseja AJUSTAR e permanecer neste Lote ???"
                Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
                If Msg = vbNo Then Exit Sub
                TxtVencimento = TxtFinanceiroVencimentoFin
            End If
            SQL = "SELECT * FROM CobDocLocal"
            SQL = SQL + " WHERE "
            SQL = SQL + " Registro =" + AspTip + TxtRegistro + AspTip
            Set TblCobDocLocal = AbreTabela.SqlSELECT(SQL)
            If Not (TblCobDocLocal.EOF) Then
                Ms = "DOCUMENTO JÁ GRAVADO NO" + Chr(13) + Chr(13)
                Ms = Ms + "LOTE : " + TblCobDocLocal("Lote") + "   GTV:" + TblCobDocLocal("Gtv") + Chr(13) + Chr(13)
                Ms = Ms + "Deseja AJUSTAR e permanecer neste Lote ???"
                Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
                If Msg = vbNo Then Exit Sub
            End If
        End If
        Botao_Gravar
        Exit Sub
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
