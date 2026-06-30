VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinMovimento 
   AutoRedraw      =   -1  'True
   Caption         =   "Cadastro de Movimentação Financeira"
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
   Icon            =   "FrmFinMovimento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraDocumento 
      Height          =   2325
      Left            =   11130
      TabIndex        =   74
      Top             =   1830
      Width           =   11175
      Begin VB.ListBox ListaDoc 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1950
         Left            =   90
         TabIndex        =   75
         ToolTipText     =   "Duplo Click Para Sair"
         Top             =   300
         Width           =   11025
      End
      Begin VB.Label LblListaDoc 
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   150
         Left            =   90
         TabIndex        =   76
         Top             =   180
         Width           =   11025
      End
   End
   Begin VB.Frame FraPrincipal 
      ClipControls    =   0   'False
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   390
      Width           =   11355
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10740
         TabIndex        =   71
         ToolTipText     =   "EFETIVAR"
         Top             =   5070
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmFinMovimento.frx":08CA
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         DragMode        =   1  'Automatic
         Height          =   495
         Index           =   1
         Left            =   8250
         Top             =   1830
         Visible         =   0   'False
         Width           =   3000
         _ExtentX        =   5292
         _ExtentY        =   873
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmFinMovimento.frx":11A4
         FillStyle       =   1
         Appearance      =   0
         Value           =   100
         FillAppearance  =   1
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         DragMode        =   1  'Automatic
         Height          =   555
         Index           =   0
         Left            =   8250
         Top             =   1320
         Visible         =   0   'False
         Width           =   3000
         _ExtentX        =   5292
         _ExtentY        =   979
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   49152
         Picture         =   "FrmFinMovimento.frx":11C0
         FillStyle       =   1
         Appearance      =   0
         Value           =   100
         IntegralWidth   =   0   'False
         FillAppearance  =   1
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   975
         Left            =   300
         TabIndex        =   38
         Top             =   3930
         Width           =   7695
         _Version        =   65536
         _ExtentX        =   13573
         _ExtentY        =   1720
         _StockProps     =   14
         Caption         =   "Tipo de Movimentação de Entradas :"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   1
         Begin VB.TextBox TxtTipoEntrada 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   40
            Top             =   300
            Width           =   580
         End
         Begin VB.Label LblCrediteEntrada 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   6250
            TabIndex        =   45
            Top             =   600
            Width           =   1320
         End
         Begin VB.Label LblDebiteEntrada 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1080
            TabIndex        =   43
            Top             =   600
            Width           =   1320
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "&Código :"
            Height          =   210
            Left            =   405
            TabIndex        =   39
            Top             =   300
            Width           =   585
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Credite:"
            Height          =   210
            Left            =   5640
            TabIndex        =   44
            Top             =   600
            Width           =   555
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "&Debite :"
            Height          =   210
            Left            =   405
            TabIndex        =   42
            Top             =   600
            Width           =   540
         End
         Begin VB.Label LblTipoEntradaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1680
            TabIndex        =   41
            Top             =   300
            Width           =   5895
         End
      End
      Begin VB.TextBox TxtEstorno 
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
         Left            =   4095
         MaxLength       =   1
         TabIndex        =   21
         Top             =   2400
         Width           =   250
      End
      Begin VB.TextBox TxtBancoTransf 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2535
         MaxLength       =   3
         TabIndex        =   36
         Top             =   3600
         Width           =   580
      End
      Begin VB.CheckBox ChkTransf 
         Alignment       =   1  'Right Justify
         Caption         =   "&Transferência:"
         Height          =   285
         Left            =   300
         TabIndex        =   34
         Top             =   3600
         Width           =   1400
      End
      Begin Threed.SSFrame FraEfetivado 
         Height          =   1188
         Left            =   8136
         TabIndex        =   50
         Top             =   3240
         Width           =   3096
         _Version        =   65536
         _ExtentX        =   5461
         _ExtentY        =   2096
         _StockProps     =   14
         Caption         =   "Efetivado"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Font3D          =   1
         Begin VB.TextBox TxtConciliado 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1530
            MaxLength       =   10
            TabIndex        =   56
            Top             =   550
            Width           =   1380
         End
         Begin VB.TextBox TxtOkEfetivar 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1300
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   52
            Top             =   250
            Width           =   250
         End
         Begin VB.TextBox TxtOkEfetivado 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2670
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   54
            Top             =   250
            Width           =   250
         End
         Begin VB.Label LblRegContabil 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Reg.Contabil : 000000000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   276
            Left            =   216
            TabIndex        =   72
            Top             =   864
            Width           =   2724
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Conciliado:"
            Height          =   210
            Left            =   195
            TabIndex        =   55
            Top             =   555
            Width           =   780
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Movimento:"
            Height          =   210
            Left            =   1800
            TabIndex        =   53
            Top             =   255
            Width           =   810
         End
         Begin VB.Label Label0 
            AutoSize        =   -1  'True
            Caption         =   "Compensar:"
            Height          =   210
            Left            =   195
            TabIndex        =   51
            Top             =   255
            Width           =   870
         End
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
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   1450
         MaxLength       =   6
         TabIndex        =   2
         Top             =   600
         Width           =   720
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3700
         MaxLength       =   2
         TabIndex        =   4
         Top             =   600
         Width           =   420
      End
      Begin VB.TextBox TxtLote 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         MaxLength       =   6
         TabIndex        =   7
         Top             =   900
         Width           =   720
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   11
         Top             =   1200
         Width           =   580
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3700
         MaxLength       =   10
         TabIndex        =   9
         Top             =   900
         Width           =   1200
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   14
         Top             =   1500
         Width           =   580
      End
      Begin VB.TextBox TxtHistorico 
         Height          =   585
         Left            =   1450
         MaxLength       =   200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         ToolTipText     =   "Duplo Click para Verificar os Documentos Analíticos"
         Top             =   1800
         Width           =   6705
      End
      Begin VB.TextBox TxtDocumento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         MaxLength       =   10
         TabIndex        =   19
         ToolTipText     =   "Duplo Click para Verificar os Documentos Analíticos"
         Top             =   2400
         Width           =   1200
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1450
         MaxLength       =   16
         TabIndex        =   23
         Top             =   2700
         Width           =   1920
      End
      Begin VB.TextBox TxtDC 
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
         Left            =   4100
         MaxLength       =   1
         TabIndex        =   25
         Top             =   2700
         Width           =   250
      End
      Begin VB.TextBox TxtCcusto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         TabIndex        =   29
         Top             =   3000
         Width           =   600
      End
      Begin VB.TextBox TxtCf 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1450
         MaxLength       =   7
         TabIndex        =   32
         Top             =   3300
         Width           =   840
      End
      Begin VB.TextBox TxtDebite 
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
         Left            =   8664
         Locked          =   -1  'True
         MaxLength       =   13
         TabIndex        =   47
         Top             =   2628
         Width           =   1600
      End
      Begin VB.TextBox TxtCredite 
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
         Left            =   8664
         Locked          =   -1  'True
         MaxLength       =   13
         TabIndex        =   49
         Top             =   2928
         Width           =   1600
      End
      Begin VB.TextBox TxtEfetivar 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6780
         MaxLength       =   10
         TabIndex        =   27
         Top             =   2700
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   59
         Top             =   5100
         Width           =   10500
         _Version        =   65536
         _ExtentX        =   18521
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   60
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmFinMovimento.frx":11DC
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   61
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmFinMovimento.frx":192E
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   62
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
         TabIndex        =   63
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmFinMovimento.frx":2080
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   64
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmFinMovimento.frx":27D2
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   65
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   66
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   1020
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
         Left            =   0
         Top             =   5280
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   14
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":2F24
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":3240
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":355C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":3878
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":4154
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":4470
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":48C4
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":4D18
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":5034
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":534E
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":5668
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":5F42
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":625C
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmFinMovimento.frx":6576
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdVer 
         Height          =   312
         Left            =   8250
         TabIndex        =   70
         Top             =   2304
         Width           =   3000
         _Version        =   65536
         _ExtentX        =   5292
         _ExtentY        =   556
         _StockProps     =   78
         Caption         =   "&VER DOCUMENTOS"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
      End
      Begin VB.Label LblSistema 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   8250
         TabIndex        =   73
         Top             =   960
         Width           =   3000
      End
      Begin VB.Label LblCrediteOk 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Inválido"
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
         Height          =   300
         Left            =   10260
         TabIndex        =   69
         Top             =   2928
         Visible         =   0   'False
         Width           =   996
      End
      Begin VB.Label LblDebiteOk 
         Alignment       =   2  'Center
         BackColor       =   &H0000C000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OK"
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
         Height          =   300
         Left            =   10260
         TabIndex        =   68
         Top             =   2628
         Visible         =   0   'False
         Width           =   996
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Estorno :"
         Height          =   210
         Left            =   3420
         TabIndex        =   20
         Top             =   2430
         Width           =   645
      End
      Begin VB.Label LblBancoTransfDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3135
         TabIndex        =   37
         Top             =   3600
         Width           =   4845
      End
      Begin VB.Label LblBancoTranf 
         AutoSize        =   -1  'True
         Caption         =   "&Banco :"
         Height          =   210
         Left            =   1800
         TabIndex        =   35
         Top             =   3630
         Width           =   555
      End
      Begin VB.Label LblUsuario 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   8130
         TabIndex        =   58
         Top             =   4590
         Width           =   3030
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Usuário:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   8130
         TabIndex        =   57
         Top             =   4410
         Width           =   675
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   300
         TabIndex        =   1
         Top             =   600
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   2895
         TabIndex        =   3
         Top             =   600
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4155
         TabIndex        =   5
         Top             =   600
         Width           =   5805
      End
      Begin VB.Label LblLote 
         AutoSize        =   -1  'True
         Caption         =   "&Lote :"
         Height          =   210
         Left            =   300
         TabIndex        =   6
         Top             =   900
         Width           =   405
      End
      Begin VB.Label LblBanco 
         AutoSize        =   -1  'True
         Caption         =   "&Banco :"
         Height          =   210
         Left            =   300
         TabIndex        =   10
         Top             =   1200
         Width           =   555
      End
      Begin VB.Label LblBancoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2055
         TabIndex        =   12
         Top             =   1200
         Width           =   5895
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   2895
         TabIndex        =   8
         Top             =   900
         Width           =   420
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo :"
         Height          =   210
         Left            =   300
         TabIndex        =   13
         Top             =   1500
         Width           =   390
      End
      Begin VB.Label LblTipoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2055
         TabIndex        =   15
         Top             =   1500
         Width           =   5895
      End
      Begin VB.Label LblHistorico 
         AutoSize        =   -1  'True
         Caption         =   "&Histórico :"
         Height          =   210
         Left            =   300
         TabIndex        =   16
         Top             =   1800
         Width           =   720
      End
      Begin VB.Label LblDocumento 
         AutoSize        =   -1  'True
         Caption         =   "&Documento :"
         Height          =   210
         Left            =   300
         TabIndex        =   18
         Top             =   2400
         Width           =   900
      End
      Begin VB.Label LblValor 
         AutoSize        =   -1  'True
         Caption         =   "&Valor :"
         Height          =   210
         Left            =   300
         TabIndex        =   22
         Top             =   2700
         Width           =   480
      End
      Begin VB.Label LblDC 
         AutoSize        =   -1  'True
         Caption         =   "&D/C :"
         Height          =   210
         Left            =   3660
         TabIndex        =   24
         Top             =   2745
         Width           =   345
      End
      Begin VB.Label LblCcusto 
         AutoSize        =   -1  'True
         Caption         =   "&C.Custo :"
         Height          =   210
         Left            =   300
         TabIndex        =   28
         Top             =   3000
         Width           =   660
      End
      Begin VB.Label LblCcustoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2085
         TabIndex        =   30
         Top             =   3000
         Width           =   5895
      End
      Begin VB.Label LblCf 
         AutoSize        =   -1  'True
         Caption         =   "&Conta Financ.:"
         Height          =   210
         Left            =   300
         TabIndex        =   31
         Top             =   3300
         Width           =   1035
      End
      Begin VB.Label LblCfDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2310
         TabIndex        =   33
         Top             =   3300
         Width           =   5655
      End
      Begin VB.Label LblDebite 
         AutoSize        =   -1  'True
         Caption         =   "&Debite :"
         Height          =   216
         Left            =   8050
         TabIndex        =   46
         Top             =   2628
         Width           =   540
      End
      Begin VB.Label LblCredite 
         AutoSize        =   -1  'True
         Caption         =   "&Credite:"
         Height          =   216
         Left            =   8050
         TabIndex        =   48
         Top             =   2928
         Width           =   552
      End
      Begin VB.Label LblEfetivar 
         AutoSize        =   -1  'True
         Caption         =   "&Efetivar/Compensar:"
         Height          =   210
         Left            =   5205
         TabIndex        =   26
         Top             =   2700
         Width           =   1470
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   810
         Left            =   10140
         Picture         =   "FrmFinMovimento.frx":6E50
         Stretch         =   -1  'True
         Top             =   150
         Width           =   900
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   67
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
         NumButtons      =   18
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
            Object.ToolTipText     =   "Consultar lançamentos desta data"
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
            Key             =   "CmdEfetivar"
            Object.ToolTipText     =   "Alterar Efetivação/CC/CF  por Registro"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdEfetivarDoc"
            Object.ToolTipText     =   "Alterar Efetivação por Documento"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConciliar"
            Object.ToolTipText     =   "Conciliação Bancária"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdDC"
            Object.ToolTipText     =   "Ajustar Debito/Crédito/C.Custo"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdLocalizar"
            Object.ToolTipText     =   "Localizar Lançamentos Sem D/C"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   14
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmFinMovimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblFinMovimento As Recordset
Dim TblFinMovimentoAux As Recordset
Dim Registro As String
Dim RegistroPartida
Dim Fisco As Boolean
Dim Dba As Boolean
Dim FiscoOK As Boolean
Dim TipoPadraoPagar As String
Dim VerificacaoContabil As Boolean
Dim DebAnterior As String
Dim CreAnterior As String
Private Sub Form_Load()
    ServerOk = "OK"
    Arq = "F:\Integrado\" + CaminhoOracle + "\Financeiro\FinPagar.Txt"
    '****************************************************************************************************************************
    On Error Resume Next
    If ArquivExiste(Arq) Then
        Open Arq For Input As #1
        Line Input #1, WW
        TipoPadraoPagar = WW
        Close #1
    End If
    '****************************************************************************************************************************
    FraDocumento.Left = 150
    FraDocumento.Top = 3000
    ReSizePosition Me
    FraDocumento.Visible = False
    Me.Show: DoEvents
    Ativa_Botao
    DoEvents
    '****************************************************************************************************************************
    TblNome = "FinMovimentoProcessoTmp"
    TblIndice = "Processo"
    If TabelaExiste(TblNome) = False Then
        SQL = "CREATE GLOBAL TEMPORARY TABLE " + CaminhoOracle + "." + UCase(TblNome) + " ON COMMIT PRESERVE ROWS AS  SELECT Processo FROM CapProcesso WHERE Processo = " + MSqlStr("X")
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE PUBLIC SYNONYM " + UCase(TblNome) + " FOR " + CaminhoOracle + "." + UCase(TblNome)
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE INDEX IX_" + UCase(TblNome) + " ON " + CaminhoOracle + "." + UCase(TblNome) + " (" + TblIndice + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Nome FROM MnuUsuario WHERE Usuario = " + AspTip + UsuarioOracle + AspTip
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Fisco = False: Dba = False: FiscoOK = False
    If InStr(Nome, "(DBA)") <> 0 Then Fisco = True: Dba = True: FiscoOK = True
    If InStr(Nome, "(ADM)") <> 0 Then Fisco = True: Dba = True
    If InStr(Nome, "(FISCO)") <> 0 Then Fisco = True: FiscoOK = True
    '****************************************************************************************************************************
    'AjustarTipoEntrada
    'AjustaProcesso
    'AjustaHistorico
    VerificacaoContabil = False
    If Transfer = "CONTABIL" Then
        VerificacaoContabil = True
        CmdOkEfetivar.Visible = False
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
        TlbOpcoes.Visible = False
    End If
    '---------------------------------------------------------------
    SQL = " SELECT Usuario FROM FinMovimentoUso WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO FinMovimentoUso (Usuario) VALUES (" + MSqlStr(UsuarioOracle) + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '---------------------------------------------------------------
End Sub
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
    If CmdVer.Caption = "&FECHAR DOCUMENTOS" Then
        FraDocumento.Visible = True
    End If
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub Ativa_Botao()
    If VerificacaoContabil = True Then Exit Sub
    CmdVer.Visible = False
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    QtdBotao = "12"
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + UCase("FinMovimento") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + QtdBotao + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + AspTip + UCase("FinMovimento") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO FinMovimento ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + UCase("FinMovimento") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Inclusão"
        Botao(2) = "Exclusão"
        Botao(3) = "Alteração"
        Botao(4) = "Verificar"
        Botao(5) = "Consultar"
        Botao(6) = "Grid de Consulta"
        Botao(7) = "Listagens"
        Botao(8) = "Efetivação Registro"
        Botao(9) = "Efetivação Documento"
        Botao(10) = "Conciliação"
        Botao(11) = "Ajustar D/C"
        Botao(12) = "Localizar D/C"
        For A = 1 To QtdBotao
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + UCase("FinMovimento") + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(QtdBotao, "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + UCase("FinMovimento") + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE Programa = " + AspTip + UCase("FinMovimento") + AspTip + Chr(13)
    SQL = SQL + " AND   Usuario = " + AspTip + UsuarioOracle + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    TlbOpcoes.Buttons(12).Enabled = True
    TlbOpcoes.Buttons(13).Enabled = True
    TlbOpcoes.Buttons(14).Enabled = True
    TlbOpcoes.Buttons(16).Enabled = True
    TlbOpcoes.Buttons(1).Visible = False
    TlbOpcoes.Buttons(2).Visible = False
    TlbOpcoes.Buttons(3).Visible = False
    TlbOpcoes.Buttons(4).Visible = False
    TlbOpcoes.Buttons(5).Visible = False
    TlbOpcoes.Buttons(6).Visible = False
    TlbOpcoes.Buttons(7).Visible = False
    TlbOpcoes.Buttons(9).Visible = False
    TlbOpcoes.Buttons(10).Visible = False
    TlbOpcoes.Buttons(12).Visible = False
    TlbOpcoes.Buttons(13).Visible = False
    TlbOpcoes.Buttons(14).Visible = False
    TlbOpcoes.Buttons(16).Visible = False
    If Not (TblCons.EOF) Then
        If Mid(TblCons("BotaoAcesso"), 1, 1) = "X" Then TlbOpcoes.Buttons(1).Visible = True
        If Mid(TblCons("BotaoAcesso"), 2, 1) = "X" Then TlbOpcoes.Buttons(2).Visible = True
        If Mid(TblCons("BotaoAcesso"), 3, 1) = "X" Then TlbOpcoes.Buttons(3).Visible = True
        If Mid(TblCons("BotaoAcesso"), 4, 1) = "X" Then TlbOpcoes.Buttons(4).Visible = True
        If Mid(TblCons("BotaoAcesso"), 5, 1) = "X" Then TlbOpcoes.Buttons(5).Visible = True
        If Mid(TblCons("BotaoAcesso"), 6, 1) = "X" Then TlbOpcoes.Buttons(6).Visible = True
        If Mid(TblCons("BotaoAcesso"), 7, 1) = "X" Then TlbOpcoes.Buttons(7).Visible = True
        If Mid(TblCons("BotaoAcesso"), 8, 1) = "X" Then TlbOpcoes.Buttons(9).Visible = True
        If Mid(TblCons("BotaoAcesso"), 9, 1) = "X" Then TlbOpcoes.Buttons(10).Visible = True
        If Mid(TblCons("BotaoAcesso"), 10, 1) = "X" Then TlbOpcoes.Buttons(12).Visible = True
        If Mid(TblCons("BotaoAcesso"), 11, 1) = "X" Then TlbOpcoes.Buttons(13).Visible = True
        If Mid(TblCons("BotaoAcesso"), 12, 1) = "X" Then TlbOpcoes.Buttons(14).Visible = True
        TlbOpcoes.Buttons(16).Visible = True
    End If
    Set TblCons = Nothing
    Gravar.Caption = ""
    Gravar.Visible = True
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
    If Opcao = "A" Or Opcao = "V" Then CmdVer.Visible = True
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(12).Enabled = False
    TlbOpcoes.Buttons(13).Enabled = False
    TlbOpcoes.Buttons(14).Enabled = False
    TlbOpcoes.Buttons(16).Enabled = False
    Limpa_Campos
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    FraEfetivado.Enabled = False
    Limpa_Campos
    If Opcao = "G" Then
        TxtRegistro.Enabled = False
        TxtBanco.Enabled = True
        TxtDocumento.Enabled = True
        TxtEfetivar.Enabled = True
        Exit Sub
    End If
    TxtRegistro.Enabled = True
    If Opcao = "D" Then
        TxtDebite.Enabled = True
        TxtCredite.Enabled = True
        TxtCCusto.Enabled = True
        Exit Sub
    End If
    If Opcao = "F" Then
        TxtCCusto.Enabled = True
        TxtTipoEntrada.Enabled = True
        TxtEfetivar.Enabled = True
        TxtCCusto.Enabled = True
        TxtTipoEntrada.Enabled = True
    End If
    If Opcao <> "F" Then
        TxtEmpresa.Enabled = True
        TxtLote.Enabled = True
        TxtBanco.Enabled = True
        TxtData.Enabled = True
        TxtTipo.Enabled = True
        TxtTipoEntrada.Enabled = True
        TxtHistorico.Enabled = True
        TxtDocumento.Enabled = True
        TxtEstorno.Enabled = True
        TxtValor.Enabled = True
        TxtDC.Enabled = True
        TxtCCusto.Enabled = True
        TxtCf.Enabled = True
        TxtDebite.Enabled = True
        TxtCredite.Enabled = True
        TxtOkEfetivar.Enabled = True
        TxtOkEfetivado.Enabled = True
        TxtConciliado.Enabled = True
        ChkTransf.Enabled = True
        TxtBancoTransf.Enabled = True
        TxtEfetivar.Enabled = True
        TxtTipoEntrada.Enabled = True
    End If
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    ChkTransf.Enabled = False
    TxtBancoTransf.Enabled = False
    TxtEmpresa.Enabled = False
    TxtLote.Enabled = False
    TxtBanco.Enabled = False
    TxtData.Enabled = False
    TxtTipo.Enabled = False
    TxtTipoEntrada.Enabled = False
    TxtHistorico.Enabled = False
    TxtDocumento.Enabled = False
    TxtEstorno.Enabled = False
    TxtValor.Enabled = False
    TxtDC.Enabled = False
    TxtCCusto.Enabled = False
    TxtCf.Enabled = False
    TxtDebite.Enabled = False
    TxtCredite.Enabled = False
    TxtEfetivar.Enabled = False
    TxtOkEfetivar.Enabled = False
    TxtOkEfetivado.Enabled = False
    TxtConciliado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM FinMovimento WHERE Registro = " + AspTip + TblFinMovimento("Registro") + AspTip
    Set TblFinMovimentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblFinMovimentoAux("Registro"))) Then TxtRegistro = TblFinMovimentoAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblFinMovimentoAux("Empresa"))) Then TxtEmpresa = TblFinMovimentoAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblFinMovimentoAux("Lote"))) Then TxtLote = TblFinMovimentoAux("Lote") Else TxtLote = ""
    If Not (IsNull(TblFinMovimentoAux("Banco"))) Then TxtBanco = TblFinMovimentoAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblFinMovimentoAux("Data"))) Then TxtData = TblFinMovimentoAux("Data") Else TxtData = ""
    If Not (IsNull(TblFinMovimentoAux("Tipo"))) Then TxtTipo = TblFinMovimentoAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblFinMovimentoAux("TipoEntrada"))) Then TxtTipoEntrada = TblFinMovimentoAux("TipoEntrada") Else TxtTipoEntrada = ""
    If Not (IsNull(TblFinMovimentoAux("Historico"))) Then TxtHistorico = TblFinMovimentoAux("Historico") Else TxtHistorico = ""
    If Not (IsNull(TblFinMovimentoAux("Documento"))) Then TxtDocumento = TblFinMovimentoAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblFinMovimentoAux("Estorno"))) Then TxtEstorno = TblFinMovimentoAux("Estorno") Else TxtEstorno = ""
    If Not (IsNull(TblFinMovimentoAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = TblFinMovimentoAux("Valor"): Mascara: TxtValor = MascRet
    If Not (IsNull(TblFinMovimentoAux("DC"))) Then TxtDC = TblFinMovimentoAux("DC") Else TxtDC = ""
    If Not (IsNull(TblFinMovimentoAux("Ccusto"))) Then TxtCCusto = TblFinMovimentoAux("Ccusto") Else TxtCCusto = ""
    If Not (IsNull(TblFinMovimentoAux("Cf"))) Then TxtCf = TblFinMovimentoAux("Cf") Else TxtCf = ""
    If Not (IsNull(TblFinMovimentoAux("Debite"))) Then TxtDebite = Trim(TblFinMovimentoAux("Debite")) Else TxtDebite = ""
    MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = Trim(MascRet)
    If Not (IsNull(TblFinMovimentoAux("Credite"))) Then TxtCredite = Trim(TblFinMovimentoAux("Credite")) Else TxtCredite = ""
    MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = Trim(MascRet)
    If Not (IsNull(TblFinMovimentoAux("Efetivar"))) Then TxtEfetivar = TblFinMovimentoAux("Efetivar") Else TxtEfetivar = ""
    If Not (IsNull(TblFinMovimentoAux("OkEfetivar"))) Then TxtOkEfetivar = TblFinMovimentoAux("OkEfetivar") Else TxtOkEfetivar = ""
    If Not (IsNull(TblFinMovimentoAux("OkEfetivado"))) Then TxtOkEfetivado = TblFinMovimentoAux("OkEfetivado") Else TxtOkEfetivado = ""
    If Not (IsNull(TblFinMovimentoAux("Conciliado"))) Then TxtConciliado = TblFinMovimentoAux("Conciliado") Else TxtConciliado = ""
    If Not (IsNull(TblFinMovimentoAux("Usuario"))) Then LblUsuario = TblFinMovimentoAux("Usuario") Else LblUsuario = ""
    If Not (IsNull(TblFinMovimentoAux("Sistema"))) Then LblSistema = TblFinMovimentoAux("Sistema") Else LblSistema = ""
    If Not (IsNull(TblFinMovimentoAux("RegContabil"))) Then LblRegContabil = "Reg.Contabil : " + TblFinMovimentoAux("RegContabil") Else LblRegContabil = "Reg.Contabil : 000000000"
    If LblUsuario = "" Then LblUsuario = UsuarioOracle
    If Not (IsNull(TblFinMovimentoAux("BancoTransf"))) Then TxtBancoTransf = TblFinMovimentoAux("BancoTransf") Else TxtBancoTransf = ""
    If Val(TxtBancoTransf) <> 0 Then ChkTransf.Value = 1
    Debite = TxtDebite
    Credite = TxtCredite
    DebAnterior = TxtDebite
    CreAnterior = TxtCredite
    RegistroPartida = TblFinMovimentoAux("RegistroPartida")
    DescricaoEmpresa
    DescricaoBanco
    DescricaoBancoTransf
    DescricaoTipo
    DescricaoTipoEntrada
    DescricaoCCusto
    DescricaoCF
    DescricaoDC
    DescricaoDebite
    DescricaoCredite
    DebCred
    Registro = TxtRegistro
    '****************************************************************************************************************************
    TestaDocumento
    '****************************************************************************************************************************
    If Debite <> TxtDebite Or Credite <> TxtCredite Then
        SQL = "UPDATE FinMovimento SET " + Chr(13)
        SQL = SQL + " Debite = " + MSqlStr(TxtDebite) + " , "
        SQL = SQL + " Credite = " + MSqlStr(TxtCredite) + "  "
        SQL = SQL + " WHERE"
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    LblDebiteOk.Visible = True
    LblCrediteOk.Visible = True
    '****************************************************************************************************************************
    If LblSistema = "" Then
        LblSistema = "DIRETO"
    End If
    If LblSistema = "" Then
        LblSistema.Visible = False
    Else
        LblSistema.Visible = True
    End If
    CarregaProcessos
End Sub
Private Sub CarregaProcessos()
    If LblSistema = "PAGAR" And Opcao = "A" Then
        SQL = "DELETE   FinMovimentoProcessoTmp  "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO FinMovimentoProcessoTmp(Processo) "
        SQL = SQL + " SELECT Processo FROM CapProcesso " + Chr(13)
        SQL = SQL + " WHERE PagamentoData = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   PagamentoDocumento||" + AspTip + "-" + AspTip + "||PagamentoEspecie = " + AspTip + TxtDocumento + AspTip + Chr(13)
        SQL = SQL + " AND   PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub Gravar_Tabela()
     If LblSistema = "" Then LblSistema = "DIRETO"
    
     '************************************************************************************************************************
     ' ANALISANDO LOCAIS DE COBRANCA DO CONTAS A RECEBER
     '************************************************************************************************************************
     If LblSistema = "RECEBER" And (TipoOracle = "INDUSTRIA" Or TipoOracle = "COMERCIO") Then
        SQL = " SELECT COUNT(*) FROM RecDocumento R,CadLocCobranca C "
        SQL = SQL + " WHERE  R.Local = C.Codigo"
        SQL = SQL + " AND    C.Banco <> " + MSqlStr(TxtBanco)
        SQL = SQL + " AND    R.Financeiro = " + MSqlStr(TxtRegistro)
        Set TblConsRec = AbreTabela.SqlSELECT(SQL)
        If TblConsRec(0) <> 0 Then
            SQL = " SELECT Codigo,Nome FROM CadLocCobranca"
            SQL = SQL + " WHERE  Banco =" + MSqlStr(TxtBanco)
            SQL = SQL + " AND    Codigo > '00'"
            SQL = SQL + " ORDER BY Codigo"
            Set TblConsBco = AbreTabela.SqlSELECT(SQL)
            NeWLocal = TblConsBco("Codigo") + "-" + TblConsBco("Nome")
            Set TblConsBco = Nothing
            Me.Hide
            Msg = MsgBox("LOCAL DE COBRANÇA NÃO CORRESPONDE AO BANCO DO LANÇAMENTO" + Chr(13) + "Gostaria que o sistema ajuste automaticamente todos osRegistros do Receber" + Chr(13) + "PARA O LOCAL DE COBRANÇA " + NelLocal, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                MsgBox "NADA ALTERADO", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                Exit Sub
            End If
            Me.Show: DoEvents
            If Msg = vbYes Then
                SQL = " UPDATE RecDocumento SET"
                SQL = SQL + " Local = " + MSqlStr(Left(NeWLocal, 2))
                SQL = SQL + " WHERE  Financeiro = " + MSqlStr(TxtRegistro)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
    End If
    '************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TxtBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TxtTipoEntrada: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = TxtHistorico: CpoMas(NCpo) = "A200"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Estorno": CpoTxt(NCpo) = TxtEstorno: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = TxtValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = TxtValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = TxtDC: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ccusto": CpoTxt(NCpo) = TxtCCusto: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = TxtCf: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Trim(TxtDebite): CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Trim(TxtCredite): CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TxtEfetivar: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = TxtOkEfetivar: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = TxtOkEfetivado: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conciliado": CpoTxt(NCpo) = TxtConciliado: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = LblUsuario: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = TxtBancoTransf: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = RegistroPartida: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = LblSistema: CpoMas(NCpo) = "A10"
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM FinMovimento "
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " OR    RegistroPartida = " + MSqlStr(RegistroPartida)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE FROM FinMovimentoReg"
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " OR    Registro = " + MSqlStr(RegistroPartida)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO FinMovimento(" + Chr(13)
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
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE FinMovimento SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Opcao = "A" Then
            SQL = "UPDATE CapProcesso SET " + Chr(13)
            SQL = SQL + " PagamentoData = " + MSqlDat(TxtData) + "," + Chr(13)
            SQL = SQL + " PagamentoDocumento =  " + MSqlStr(Left(TxtDocumento, 6)) + "," + Chr(13)
            SQL = SQL + " PagamentoEspecie =  " + MSqlStr(Right(TxtDocumento, 2)) + "," + Chr(13)
            SQL = SQL + " PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Processo IN (SELECT Processo FROM FinMovimentoProcessoTmp)" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + "   ( " + Chr(13)
            SQL = SQL + "    PagamentoData <> " + MSqlDat(TxtData) + Chr(13)
            SQL = SQL + "    OR  PagamentoDocumento <>  " + MSqlStr(Left(TxtDocumento, 6)) + Chr(13)
            SQL = SQL + "    OR  PagamentoEspecie <>  " + MSqlStr(Right(TxtDocumento, 2)) + Chr(13)
            SQL = SQL + "    OR  PagamentoBanco <> " + MSqlStr(TxtBanco) + Chr(13)
            SQL = SQL + "    )"
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
End Sub
Private Sub Limpa_Campos()
    If VerificacaoContabil = True Then Exit Sub
    FraDocumento.Visible = False
    CmdVer.Caption = "&VER DOCUMENTOS"
    '****************************************************************************************************************************
    LblRegContabil = "Reg.Contabil : 000000000"
    LblSistema = ""
    LblSistema.Visible = False
    LblDebiteOk.Visible = False
    LblCrediteOk.Visible = False
    '****************************************************************************************************************************
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtLote = ""
    TxtBanco = ""
    TxtData = ""
    TxtTipo = ""
    TxtTipoEntrada = ""
    TxtHistorico = ""
    TxtDocumento = ""
    TxtEstorno = ""
    TxtValor = ""
    TxtDC = ""
    TxtCCusto = ""
    TxtCf = ""
    TxtDebite = ""
    TxtCredite = ""
    TxtEfetivar = ""
    TxtOkEfetivar = ""
    TxtOkEfetivado = ""
    TxtConciliado = ""
    LblUsuario.Caption = ""
    LblEmpresaDescricao.Caption = ""
    LblBancoDescricao.Caption = ""
    LblTipoDescricao.Caption = ""
    LblTipoEntradaDescricao.Caption = ""
    LblDebiteEntrada.Caption = ""
    LblCrediteEntrada.Caption = ""
    LblCCustoDescricao.Caption = ""
    LblCfDescricao.Caption = ""
    ChkTransf.Value = 0
    TxtBancoTransf = ""
    LblBancoTransfDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    On Error Resume Next
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtLote = "" Then TxtLote.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtTipoEntrada = "" Then TxtTipoEntrada.SetFocus: Exit Sub
    If TxtHistorico = "" Then TxtHistorico.SetFocus: Exit Sub
    If Trim(TxtDocumento) = "" Then TxtDocumento = Format(TblWorkEmp("Data"), "ddmmyy"): TxtDocumento.SetFocus: Exit Sub
    'If TxtEstorno = "" Then TxtEstorno.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    If TxtDC = "" Then TxtDC.SetFocus: Exit Sub
    If TxtCCusto = "" Then TxtCCusto = "00000": TxtCCusto.SetFocus: Exit Sub
    If TxtCf = "" Then TxtCf.SetFocus: Exit Sub
    'If TxtDebite = "" Then TxtDebite.SetFocus: Exit Sub
    'If TxtCredite = "" Then TxtCredite.SetFocus: Exit Sub
    If TxtEfetivar = "" Then TxtEfetivar.SetFocus: Exit Sub
    'If TxtOkEfetivar = "" Then TxtOkEfetivar.SetFocus: Exit Sub
    'If TxtOkEfetivado = "" Then TxtOkEfetivado.SetFocus: Exit Sub
    'If TxtConciliado = "" Then TxtConciliado.SetFocus: Exit Sub
    If ChkTransf.Value = 1 And TxtBancoTransf = "" Then TxtBancoTransf.SetFocus
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub LblSistema_KeyPress(KeyAscii As Integer)
    Botao_Gravar
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    TxtDebite.Locked = True
    TxtCredite.Locked = True
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdEfetivar" Then
        Opcao = "F"
        Desativa_Botao
        Gravar.Caption = "&Alterar data efetivação por registro"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdEfetivarDoc" Then
        Opcao = "G"
        Gravar.Caption = "&Alterar data efetivação por documento"
        Gravar.Enabled = False
        Limpa_Campos
        Ativa_Campos
        TxtBanco.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdDC" Then
        Opcao = "X"
        Me.Hide
        Msg = MsgBox("Gostaria que o sistema ajuste automaticamente todos os Débitos e Creditos dos lançamentos deste mês ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then
            AjustarDCAtu
            Exit Sub
        Else
            Exit Sub
        End If
        TxtDebite.Locked = False
        TxtCredite.Locked = False
        Opcao = "D"
        Desativa_Botao
        Gravar.Caption = "&Alterar Debito e Credito"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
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
    If Button.Key = "CmdConciliar" Then
        FrmGridFinConciliacao.Show
    End If
    If Button.Key = "CmdConsultar" Then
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
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelFinMovimento.Show
        Unload Me
    End If
    If Button.Key = "CmdLocalizar" Then
        Opcao = "L"
        LocalizarDc
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridFinMovimento.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    If TxtBanco = "100" And TxtDC = "C" And MVal(TxtBancoTransf) = 0 Then
        Me.Hide
        MsgBox "LANÇAMENTO SOMENTE PELO MÓDULO CAIXA PAGAMENTO...", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtBanco.SetFocus
        Exit Sub
    End If
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If VerificacaoContabil = True Then
        Unload Me
        Exit Sub
    End If
    If TxtBanco = "100" And TxtDC = "C" And MVal(TxtBancoTransf) = 0 Then
        Me.Hide
        MsgBox "LANÇAMENTO SOMENTE PELO MÓDULO CAIXA PAGAMENTO...", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtBanco.SetFocus
        Exit Sub
    End If
    Dim Troca As String
    Dim QtdReg As Integer
    If Opcao = "G" Then
        SQL = "UPDATE FinMovimento SET " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtEfetivar: Mascara
        SQL = SQL + " Efetivar = " + MascRetSql
        SQL = SQL + " WHERE"
        SQL = SQL + " Banco = " + MSqlStr(TxtBanco)
        SQL = SQL + " AND "
        SQL = SQL + " Documento = " + AspTip + TxtDocumento + AspTip
        AbreTabela.SqlSELECT (SQL)
        Limpa_Campos
        Gravar.Enabled = False
        TxtBanco.SetFocus
        Exit Sub
    End If
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    If CaminhoCliente = "BALAU" Then
        If Opcao = "I" Or Opcao = "A" Then
            If UCase(LblDebiteOk) = UCase("Inválido") Or UCase(LblCrediteOk) = UCase("Inválido") Then
                MsgBox "LANÇAMENTO COM CONTA CONTÁBIL INVÁLIDA...", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                TxtBanco.SetFocus
                Exit Sub
            End If
        End If
    End If
    If Opcao = "I" And ChkTransf.Value = 0 Then
        RegistroPartida = TxtRegistro
        Gravar_Tabela
    End If
    If Opcao = "I" And ChkTransf.Value = 1 Then
        Registrotmp = TxtRegistro
        RegistroPartida = Registrotmp
        Gravar_Tabela
        RegistroPartida = TxtRegistro
        TxtRegistro = MFormat(Registrotmp + 1, "######")
        Troca = TxtDebite: TxtDebite = Trim(TxtCredite): TxtCredite = Trim(Troca)
        Troca = TxtBanco: TxtBanco = TxtBancoTransf: TxtBancoTransf = Troca
        If TxtDC = "D" Then TxtDC = "C" Else TxtDC = "D"
        MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
        MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
        MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
        Gravar_Tabela
    End If
    If Opcao = "E" Then
        Gravar_Tabela
    End If
    If Opcao = "F" Then
        Gravar_Tabela
    End If
    If Opcao = "A" Or Opcao = "D" Then
        SQL = " SELECT COUNT(*) FROM FinMovimento" + Chr(13)
        SQL = SQL + " WHERE RegistroPartida = " + MSqlStr(RegistroPartida)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        QtdReg = TblCons(0)
        Set TblCons = Nothing
        If QtdReg = 1 And ChkTransf.Value = 0 Then
            Gravar_Tabela
        End If
        If QtdReg = 1 And ChkTransf.Value = 1 Then
            RegistroOriginal = TxtRegistro
            '************************************************************************************************************************
            SQL = "DELETE FROM FinMovimento "
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
            SQL = SQL + " OR    RegistroPartida = " + MSqlStr(RegistroPartida)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "DELETE FROM FinMovimentoReg"
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
            SQL = SQL + " OR    Registro = " + MSqlStr(RegistroPartida)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            Opcao = "I"
            SQL = " SELECT MAX(Registro) AS  Registro" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT MAX(Registro) AS  Registro" + Chr(13)
            SQL = SQL + "       FROM FinMovimentoReg" + Chr(13)
            SQL = SQL + "       WHERE Registro BETWEEN '000001' AND '999999'" + Chr(13)
            SQL = SQL + "       UNION " + Chr(13)
            SQL = SQL + "       SELECT MAX(Registro) AS  Registro" + Chr(13)
            SQL = SQL + "       FROM FinMovimento" + Chr(13)
            SQL = SQL + "       WHERE Registro BETWEEN '000001' AND '999999'" + Chr(13)
            SQL = SQL + "      )"
            Set TblSicPed = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblSicPed("Registro")) Then
                TxtRegistro = "000001"
            Else
                TxtRegistro = MFormat(TblSicPed("Registro") + 1, "######")
            End If
            Gravar_Tabela
            Opcao = "A"
            TxtRegistro = RegistroOriginal
            Troca = TxtDebite: TxtDebite = Trim(TxtCredite): TxtCredite = Trim(Troca)
            Troca = TxtBanco: TxtBanco = TxtBancoTransf: TxtBancoTransf = Troca
            If TxtDC = "D" Then TxtDC = "C" Else TxtDC = "D"
            MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
            MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
            MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
            MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
            Gravar_Tabela
        End If
        If QtdReg = 2 And ChkTransf.Value = 0 Then
            Gravar_Tabela
            SQL = " SELECT Registro FROM FinMovimento"
            SQL = SQL + " WHERE"
            SQL = SQL + " RegistroPartida = " + MSqlStr(RegistroPartida)
            SQL = SQL + " AND "
            SQL = SQL + " Registro <> " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            RegistroExcluir = TblCons("Registro")
            Set TblCons = Nothing
            SQL = "DELETE FROM FinMovimento WHERE Registro = " + AspTip + RegistroExcluir + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
        If QtdReg = 2 And ChkTransf.Value = 1 Then
            Gravar_Tabela
            SQL = " SELECT Registro FROM FinMovimento"
            SQL = SQL + " WHERE"
            SQL = SQL + " RegistroPartida = " + MSqlStr(RegistroPartida)
            SQL = SQL + " AND "
            SQL = SQL + " Registro <> " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            RegistroAlterar = TblCons("Registro")
            Set TblCons = Nothing
            Troca = TxtDebite: TxtDebite = Trim(TxtCredite): TxtCredite = Trim(Troca)
            Troca = TxtBanco: TxtBanco = TxtBancoTransf: TxtBancoTransf = Troca
            If TxtDC = "D" Then TxtDC = "C" Else TxtDC = "D"
            TxtRegistro = RegistroAlterar
            MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
            MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
            MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
            MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
            Gravar_Tabela
        End If
    End If
    Limpa_Campos
    If VerificacaoContabil = True Then
        MsgBox UCase(MCenterSt("Caso fora feito Alteração deste Lançamento", 60) + Chr(13) + Chr(13) + MCenterSt("Ajuste-o também na Contabilidade", 60) + Chr(13) + Chr(13) + MCenterSt("Sugerimos que seja excluido o Lote e Carregado Novamente", 60)), vbExclamation, "Atenção !!!"
        Unload Me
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
    TblFinMovimento.MoveFirst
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
    If TblFinMovimento.BOF Then Exit Sub
    TblFinMovimento.MovePrevious
    If TblFinMovimento.BOF Then Exit Sub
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
    If TblFinMovimento.EOF Then Exit Sub
    TblFinMovimento.MoveNext
    If TblFinMovimento.EOF Then Exit Sub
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
    TblFinMovimento.MoveLast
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
    TblFinMovimento.MoveFirst
    TblFinMovimento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    On Error Resume Next
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM FinMovimento"
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    MascTip = "##/##/##": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Data = " + MascRetSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Value = 0
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) <> 0 Then
            Navega.Max = TblCons(0)
        Else
            Limpa_Campos
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não existe nenhum lançamento em " + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + " para ser consultado nesta empresa ...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Registro FROM FinMovimento"
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    MascTip = "##/##/##": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Data = " + MascRetSql
    SQL = SQL + " ORDER BY Registro"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    TblFinMovimento.MoveFirst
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
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM FinMovimento"
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    MascTip = "##/##/##": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Data = " + MascRetSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Value = 0
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) <> 0 Then
            Navega.Max = TblCons(0)
        Else
            Limpa_Campos
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não existe nenhum lançamento em " + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + " para ser consultado nesta empresa ...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Registro FROM FinMovimento"
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    MascTip = "##/##/##": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Data = " + MascRetSql
    SQL = SQL + " ORDER BY Empresa"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    TblFinMovimento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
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
    If VerificacaoContabil = True Then Exit Sub
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        SQL = " SELECT MAX(Registro) AS  Registro" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT MAX(Registro) AS  Registro" + Chr(13)
        SQL = SQL + "       FROM FinMovimentoReg" + Chr(13)
        SQL = SQL + "       WHERE Registro BETWEEN '000001' AND '999999'" + Chr(13)
        SQL = SQL + "       UNION " + Chr(13)
        SQL = SQL + "       SELECT MAX(Registro) AS  Registro" + Chr(13)
        SQL = SQL + "       FROM FinMovimento" + Chr(13)
        SQL = SQL + "       WHERE Registro BETWEEN '000001' AND '999999'" + Chr(13)
        SQL = SQL + "      )"
        Set TblConsFinMov = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblConsFinMov("Registro")) Then
            TxtRegistro = "000001"
        Else
            TxtRegistro = MFormat(TblConsFinMov("Registro") + 1, "######")
        End If
        MaxReg = TxtRegistro
        MaxMax = MFormat(TblConsFinMov("Registro") + 1, "######")
        Arquivo.BeginTrans
        Screen.MousePointer = vbHourglass
        If Val(MaxReg) > 1 Then
            For Maximo = MVal(MaxReg) - 1 To MVal(MaxReg) - 100 Step -1
                If Maximo > 0 Then
                    TxtRegistro = MFormat(Maximo, "######")
                    SQL = " SELECT Registro FROM FinMovimentoReg WHERE Registro = " + MSqlStr(TxtRegistro) + " FOR UPDATE"
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        Screen.MousePointer = 0
                        Exit For
                    End If
                    Set TblCons = Nothing
                End If
            Next Maximo
            Set TblCons = Nothing
        Else
            MaxMax = "000001"
        End If
        Arquivo.CommitTrans
        Screen.MousePointer = 0
        '************************************************************************************************************************
        TxtRegistro = MaxMax
        '************************************************************************************************************************
        SQL = "INSERT INTO FinMovimentoReg NOLOGGING (Registro,Usuario)"
        SQL = SQL + "VALUES ("
        SQL = SQL + AspTip + MaxMax + AspTip + ","
        SQL = SQL + AspTip + UsuarioOracle + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO FinMovimentoReg NOLOGGING (Registro,Usuario)"
        SQL = SQL + "VALUES ("
        SQL = SQL + AspTip + MFormat(MaxMax + 1, "######") + AspTip + ","
        SQL = SQL + AspTip + UsuarioOracle + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Else
        If TxtRegistro = "" Then
            SQL = " SELECT MAX(Registro) AS  Registro FROM FinMovimento"
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = MFormat(TblFinMovimento(0), "######")
            Set TblFinMovimento = Nothing
        End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If VerificacaoContabil = True Then Exit Sub
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridFinMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        If VerificacaoContabil = True Then KeyAscii = 0: Exit Sub
        TxtRegistro = ""
        Opcao = ""
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        'If Opcao <> "F" Then
        SendKeys "{TAB}": Exit Sub
        'Else
        'TxtEfetivar.SetFocus: Exit Sub
        'End If
    End If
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
    If LblUsuario = "" Then LblUsuario = UsuarioOracle
    MascTip = "######": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    SQL = " SELECT Registro, Empresa, OkEfetivado, OkEfetivar,Sistema FROM FinMovimento WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
           
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
      ' If TblFinMovimento("Sistema") <> "DIRETO" And Dba = False Then
      '     Ler_Tabela
      '
      '     MsgBox "Manutenção Proibida para este Tipo de Lançamento ...", vbExclamation, "Atenção !!!"
      '
      '     TxtRegistro.SetFocus
      '     Exit Sub
      ' End If
        If VerificacaoContabil = False Then
            If TblFinMovimento("Empresa") <> TblWorkEmp("Empresa") Then
               
                MsgBox "Não Cadastrado para esta empresa ", vbExclamation, "Atenção !!!"
                
                On Error Resume Next
                TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Opcao = "F" Then
            If Not (IsNull(TblFinMovimento("OkEfetivar"))) Then
                Ler_Tabela
               
                MsgBox "Compensação já efetivada", vbExclamation, "Atenção !!!"
                
                Exit Sub
            End If
        End If
        If Opcao = "A" Or Opcao = "E" Then
             If Not (IsNull(TblFinMovimento("OkEfetivado"))) Then
                 Ler_Tabela
                 If VerificacaoContabil = False Then
                    MsgBox "Já Efetivado", vbExclamation, "Atenção !!!"
                    If FiscoOK = False Or Opcao = "E" Then TxtRegistro.SetFocus: Exit Sub
                 End If
                 Desativa_Campos
                 TxtRegistro.Enabled = True
                 If MVal(Right(LblRegContabil, 10)) = 0 Then
                    If CDate(TxtData) >= CDate(Date) - 7 Or FiscoOK = True Then
                       TxtTipo.Enabled = True
                       TxtDocumento.Enabled = True
                       TxtTipoEntrada.Enabled = True
                       If FiscoOK = True Then
                          ChkTransf.Enabled = True
                          TxtBancoTransf.Enabled = True
                       End If
                       TxtTipo.SetFocus
                    End If
                 End If
                 Exit Sub
             End If
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Or Opcao = "D" Or Opcao = "F" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "D" Or Opcao = "F" Or Opcao = "E" Or Opcao = "V" Then
           
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "I" And TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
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
        FrmGridCadEmpresa.Show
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
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
        If TblWorkEmp("Empresa") <> TxtEmpresa Then
            Me.Hide
            MsgBox "Obrigatório ser empresa  : " + TblWorkEmp("Empresa"), vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtEmpresa.SetFocus
        End If
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            Me.Hide
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLote_GotFocus()
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "I" And TxtLote = "" Then
        SQL = " SELECT MAX(Lote) AS  Lote FROM FinMovimento"
        SQL = SQL + " WHERE "
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        SQL = SQL + " Data = " + MascRetSql
        Set TblConsLote = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblConsLote("Lote"))) Then
            TxtLote = TblConsLote("Lote")
        Else
            TxtLote = "000001"
        End If
        Set TblConsLote = Nothing
    End If
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub TxtBanco_GotFocus()
    If Opcao = "G" And TxtDocumento = "" Then
        TxtValor = ""
    End If
    MensStatusBar "[F1]-Grid"
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBanco = ""
        FocoPoint = True
        Set Foco = Me.TxtBanco
        FrmGridCadBanco.Show
    End If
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        TxtBanco = MFormat(TxtBanco, "###")
        If Opcao <> "G" Then
            SendKeys "{TAB}"
        Else
            TxtDocumento.SetFocus
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        DescricaoBanco
    End If
End Sub
Private Sub DescricaoBanco()
    On Error Resume Next
    SQL = " SELECT Nome, Empresa FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If (Opcao = "I" Or Opcao = "A") And TxtBanco = "000" Then
           Me.Hide
           MsgBox "Banco Invalido !!!", vbExclamation, "Atenção !!!"
           Me.Show: DoEvents
           TxtBanco.SetFocus
           Exit Sub
        End If
        LblBancoDescricao.Caption = TblCons("Nome")
        If Not (TxtBanco = "251" Or TxtBanco >= "900") Then
            If TblCons("Empresa") <> TblWorkEmp("Empresa") Then
                Me.Hide
                MsgBox "Não Pertence a esta empresa", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                Set TblCons = Nothing
                If Opcao <> "C" Then TxtEmpresa.SetFocus
                Exit Sub
            End If
        End If
        DebCred
    Else
        LblBancoDescricao.Caption = ""
        If TxtBanco <> "" Then
            Me.Hide
            MsgBox "Banco Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtBanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "I" And (TxtData = "" Or Val(TxtData) = 0) Then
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
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtTipo
        Transfer = "F": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        MascTip = "###": MascCpo = TxtTipo: Mascara: TxtTipo = MascRet
        If Opcao = "I" Then TxtHistorico = ""
        DescricaoTipo
    End If
    TestaDocumento
End Sub
Private Sub DescricaoTipo()
    If TxtTipo = "000" Then
        Me.Hide
        MsgBox "Tipo não permitido para o Financeiro", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtTipo.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescricao.Caption = TblCons("Nome")
        If Opcao = "I" Or TxtHistorico = "" Then TxtHistorico = TblCons("Nome")
        If Opcao = "I" Or TxtCf = "" Then TxtCf = TblCons("CF")
        If Opcao = "I" Or CaminhoCliente = "PINHAL" Then
            TxtCCusto = "000" + TblWorkEmp("Empresa")
            DescricaoCCusto
        End If
        If Opcao = "I" Or TxtCCusto = "" Then TxtCCusto = TblCons("CC")
        If Opcao = "I" And TxtDC = "" Then
            ContaDebite = TblCons("Debite")
            ContaCredite = TblCons("Credite")
            If (Left(ContaDebite, 6) = "110101" Or Left(ContaDebite, 6) = "110102") And Left(ContaCredite, 6) <> "110101" And Left(ContaCredite, 6) <> "110102" Then
               TxtDC = "D"
            Else
               TxtDC = "C"
            End If
        End If
        If Opcao = "I" Or ((Opcao = "A" Or Opcao = "D" Or Opcao = "L") And LblSistema = "DIRETO") Then
            If IsNull(TblCons("Financeiro")) And TxtEstorno = "" Then
                Ms = "TIPO NÃO DEFINIDO PARA FINANCEIRO" + Chr(13) + Chr(13) + " LANÇADO ESTORNO AUTOMATICAMENTE"
                MsgBox Ms, vbExclamation, "Atenção !!!"
                TxtEstorno = "X"
                If Opcao = "A" Or Opcao = "L" Then
                   SQL = "UPDATE FinMovimento SET Estorno = 'X' WHERE Registro = " + MSqlStr(TxtRegistro)
                   AbreTabela.SqlSELECT (SQL)
                End If
            End If
        End If
        DescricaoCF
        DescricaoCCusto
        DebCred
    Else
        LblTipoDescricao.Caption = ""
        If TxtTipo <> "" Then
            Me.Hide
            MsgBox "Tipo Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtTipo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoEntrada_GotFocus()
    If TxtTipo <> "" And TxtTipoEntrada = "" Then TxtTipoEntrada = TxtTipo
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
        Transfer = "F": FrmGridCadTipoMovimento.Show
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
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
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
    If TxtTipoEntrada = "000" Then
        Me.Hide
        MsgBox "Tipo não permitido para o Financeiro", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtTipoEntrada.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoEntrada + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoEntradaDescricao.Caption = TblCons("Nome")
        LblDebiteEntrada.Caption = TblCons("Debite")
        LblCrediteEntrada.Caption = TblCons("Credite")
    Else
        LblTipoEntradaDescricao.Caption = ""
        LblDebiteEntrada.Caption = ""
        LblCrediteEntrada.Caption = ""
        If TxtTipoEntrada <> "" Then
            Me.Hide
            MsgBox "TipoEntrada Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtTipoEntrada.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistorico_GotFocus()
    TxtHistorico.SelStart = 0
    TxtHistorico.SelLength = Len(TxtHistorico)
    TxtHistorico.BackColor = &H80000016
End Sub
Private Sub TxtHistorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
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
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
End Sub
Private Sub TxtEstorno_DblClick()
    If Trim(TxtEstorno) = "" Then TxtEstorno = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEstorno) = "X" Then TxtEstorno = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstorno_GotFocus()
    TxtEstorno.SelStart = 0
    TxtEstorno.SelLength = Len(TxtEstorno)
    TxtEstorno.BackColor = &H80000016
End Sub
Private Sub TxtEstorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstorno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtEstorno_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstorno_LostFocus()
    TxtEstorno.BackColor = &H80000005
    DebCred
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao <> "G" Then
            If Opcao = "A" And TxtHistorico.Enabled = False Then
                Botao_Gravar
                Exit Sub
            Else
                SendKeys "{TAB}"
                Exit Sub
            End If
        Else
            LocalizaDocumento
            TxtEfetivar.SetFocus
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
    If LblSistema = "PAGAR" Then
       If Len(TxtDocumento) <> 9 Or Mid(TxtDocumento, 7, 1) <> "-" Then
          Me.Hide
          MsgBox "DOCUMENTO INVALIDO - USE O FORMATO (NNNNNN-EE)", vbExclamation, "Atenção ! ! !"
          Me.Show: DoEvents
          TxtDocumento.SetFocus
          Exit Sub
       End If
    End If
    If TxtDocumento = "" Or TxtDocumento = "0" Then TxtDocumento = Right(TxtRegistro, 8)
    TestaDocumento
End Sub
Private Sub TxtDocumento_DblClick()
    CarregaDocumento
End Sub
Private Sub TestaDocumento()
    If TxtRegistro = "" Then Exit Sub
    If LblSistema = "PAGAR" Then
        SQL = " UPDATE CapProcesso SET OkFinanceiro = " + MSqlStr("X") + ",Financeiro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " WHERE Processo IN (" + MSqlStr(Replace(MRight(TxtHistorico, "PROC:"), "/", "','")) + ")"
        SQL = SQL + " AND   NVL(Financeiro,' ') <> " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '*********************************************************************************************************************************************************************
        SQL = " UPDATE CapProcesso SET OkFinanceiro = " + MSqlStr("X") + ",Financeiro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " WHERE PagamentoData  = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   Cancelamento >= " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   PagamentoDocumento||" + MSqlStr("-") + "||CapProcesso.PagamentoEspecie = " + MSqlStr(TxtDocumento) + Chr(13)
        SQL = SQL + " AND   PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " AND   Financeiro IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*********************************************************************************************************************************************************************
        SQL = " SELECT Count(*)"
        SQL = SQL + " FROM CapProcesso,CadFornecedor  " + Chr(13)
        SQL = SQL + " WHERE CapProcesso.Fornecedor = CadFornecedor.Codigo"
        SQL = SQL + " AND ("
        SQL = SQL + "     CapProcesso.PagamentoData = " + MSqlDat(TxtData)
        SQL = SQL + "     OR CapProcesso.Cancelamento >= " + MSqlDat(TxtData)
        SQL = SQL + "     )"
        SQL = SQL + " AND CapProcesso.PagamentoDocumento||" + AspTip + "-" + AspTip + "||CapProcesso.PagamentoEspecie = " + AspTip + TxtDocumento + AspTip + Chr(13)
        SQL = SQL + " AND CapProcesso.PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " ORDER BY CapProcesso.Fornecedor,CapProcesso.Processo "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            Ms = "Lançamento do Contas a Pagar com Documento Não Relacionado" + Chr(13) + Chr(13)
            Ms = Ms + "                           VERIFIQUE NO CONTAS A PAGAR" + Chr(13) + Chr(13)
            Ms = Ms + "                           Data Pagamento             : " + TxtData + Chr(13)
            Ms = Ms + "                           Documento Pagamento : " + TxtDocumento + Chr(13)
            Ms = Ms + "                           Banco Pagamento           :             " + TxtBanco + Chr(13)
            MsgBox UCase(Ms), vbExclamation, "Atenção !!!"
        End If
        Set TblCons = Nothing
    End If
    If LblSistema = "CANC.PAGAR" Then
        SQL = " UPDATE CapProcesso SET  OkFinanceiro = " + MSqlStr("X") + ",FinanceiroCanc = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " WHERE Processo IN (" + MSqlStr(Replace(MRight(TxtHistorico, "PROC:"), "/", "','")) + ")"
        SQL = SQL + " AND   NVL(FinanceiroCanc,' ') <> " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '*********************************************************************************************************************************************************************
        SQL = " UPDATE CapProcesso SET  OkFinanceiro = " + MSqlStr("X") + ",FinanceiroCanc = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " WHERE Cancelamento = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   PagamentoDocumento||" + MSqlStr("-") + "||CapProcesso.PagamentoEspecie = " + MSqlStr(TxtDocumento) + Chr(13)
        SQL = SQL + " AND   PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " AND   Financeiro IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*********************************************************************************************************************************************************************
        SQL = " SELECT Count(*)"
        SQL = SQL + " FROM CapProcesso,CadFornecedor  " + Chr(13)
        SQL = SQL + " WHERE CapProcesso.Fornecedor = CadFornecedor.Codigo"
        SQL = SQL + " AND   CapProcesso.Cancelamento >= " + MSqlDat(TxtData)
        SQL = SQL + " AND CapProcesso.PagamentoDocumento||" + AspTip + "-" + AspTip + "||CapProcesso.PagamentoEspecie = " + AspTip + TxtDocumento + AspTip + Chr(13)
        SQL = SQL + " AND CapProcesso.PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " ORDER BY CapProcesso.Fornecedor,CapProcesso.Processo "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            Ms = "Lançamento do Contas a Pagar com Documento Não Relacionado" + Chr(13) + Chr(13)
            Ms = Ms + "                           VERIFIQUE NO CONTAS A PAGAR" + Chr(13) + Chr(13)
            Ms = Ms + "                           Data Pagamento             : " + TxtData + Chr(13)
            Ms = Ms + "                           Documento Pagamento : " + TxtDocumento + Chr(13)
            Ms = Ms + "                           Banco Pagamento           :             " + TxtBanco + Chr(13)
            MsgBox UCase(Ms), vbExclamation, "Atenção !!!"
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub LocalizaDocumento()
    If Opcao <> "G" Then Exit Sub
    SQL = " SELECT Registro, OkEfetivado, OkEfetivar FROM FinMovimento "
    SQL = SQL + " WHERE"
    SQL = SQL + " Banco = " + MSqlStr(TxtBanco)
    SQL = SQL + " AND "
    SQL = SQL + " Documento = " + AspTip + TxtDocumento + AspTip
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        If Not (IsNull(TblFinMovimento("OkEfetivar"))) Then
            Ler_Tabela
            Me.Hide
            MsgBox "Compensação já efetivada", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtDocumento.SetFocus
            Exit Sub
        End If
    Else
        Me.Hide
        MsgBox "Documento Não Cadastrado", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        Limpa_Campos
        TxtBanco.SetFocus
        Exit Sub
    End If
    Ler_Tabela
    Botao_Gravar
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
        MascTip = "99999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
    End If
End Sub
Private Sub TxtDC_Change()
    DescricaoDC
End Sub
Private Sub TxtDC_GotFocus()
    TxtDC.SelStart = 0
    TxtDC.SelLength = Len(TxtDC)
    TxtDC.BackColor = &H80000016
End Sub
Private Sub TxtDC_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("C") Or KeyAscii = Asc("D")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDC_LostFocus()
    TxtDC.BackColor = &H80000005
    DescricaoDC
    DebCred
End Sub
Private Sub DescricaoDC()
    If TxtDC = "D" Then
        LblBancoTranf = "&Banco [C] :"
    Else
        LblBancoTranf = "&Banco [D] :"
    End If
End Sub
Private Sub TxtCCusto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCCusto.SelStart = 0
    TxtCCusto.SelLength = Len(TxtCCusto)
    TxtCCusto.BackColor = &H80000016
End Sub
Private Sub TxtCCusto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCCusto = ""
        FocoPoint = True
        Set Foco = Me.TxtCCusto
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCCusto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCCusto_LostFocus()
    TxtCCusto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCCusto) <> 0 Then
        CCusto = Vinculo_CCusto(TxtCCusto)
        MascTip = "#####": MascCpo = TxtCCusto: Mascara: TxtCCusto = MascRet
        DescricaoCCusto
    End If
End Sub
Private Sub DescricaoCCusto()
    On Error Resume Next
    SQL = " SELECT * FROM CadCCusto WHERE Codigo = " + AspTip + TxtCCusto + AspTip
    Set TblConsCC = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCC.EOF) Then
        LblCCustoDescricao.Caption = TblConsCC("Nome")
    Else
        LblCCustoDescricao.Caption = ""
        If TxtCCusto <> "" Then
            Me.Hide
            MsgBox "Ccusto Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtCCusto.SetFocus
        End If
    End If
    Set TblConsCC = Nothing
End Sub
Private Sub TxtCf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCf.SelStart = 0
    TxtCf.SelLength = Len(TxtCf)
    TxtCf.BackColor = &H80000016
End Sub
Private Sub TxtCf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCf = ""
        FocoPoint = True
        Set Foco = Me.TxtCf
        FrmGridCadBancoCf.Show
    End If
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCf_LostFocus()
    TxtCf.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCf) <> 0 Then
        MascTip = "#######": MascCpo = TxtCf: Mascara: TxtCf = MascRet
        DescricaoCF
    End If
End Sub
Private Sub DescricaoCF()
    On Error Resume Next
    SQL = " SELECT * FROM CadBancoCF WHERE Codigo = " + AspTip + TxtCf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfDescricao.Caption = TblCons("Nome")
    Else
        LblCfDescricao.Caption = ""
        If TxtCf <> "" Then
            Me.Hide
            MsgBox "Cf Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtCf.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDebite_GotFocus()
    MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
    TxtDebite.SelStart = 0
    TxtDebite.SelLength = Len(TxtDebite)
    TxtDebite.BackColor = &H80000016
End Sub
Private Sub TxtDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebite_LostFocus()
    TxtDebite.BackColor = &H80000005
    MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
    DescricaoDebite
End Sub
Private Sub DescricaoDebite()
    LblDebiteOk.Visible = False
    If TxtRegistro = "" Then Exit Sub
    LblDebiteOk.Visible = True
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + AspTip + Replace(TxtDebite, "00000-0", "") + AspTip
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtDebite.ForeColor = &H80000008
        LblDebiteOk.BackColor = &HC000&: LblDebiteOk = "OK"
    Else
        TxtDebite.ForeColor = &HC0&
        LblDebiteOk.BackColor = &HFF&: LblDebiteOk = "Inválido"
    End If
    Set TblCons = Nothing
    If Mid(TxtDebite, 7, 5) = "00000" Then LblDebiteOk.BackColor = &HFF&: LblDebiteOk = "Inválido"
End Sub
Private Sub TxtCredite_GotFocus()
    MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
    TxtCredite.SelStart = 0
    TxtCredite.SelLength = Len(TxtCredite)
    TxtCredite.BackColor = &H80000016
End Sub
Private Sub TxtCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredite_LostFocus()
    TxtCredite.BackColor = &H80000005
    MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
    DescricaoCredite
End Sub
Private Sub DescricaoCredite()
    LblCrediteOk.Visible = False
    If TxtRegistro = "" Then Exit Sub
    LblCrediteOk.Visible = True
    SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + AspTip + Replace(TxtCredite, "00000-0", "") + AspTip
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtCredite.ForeColor = &H80000008
        LblCrediteOk.BackColor = &HC000&: LblCrediteOk = "OK"
    Else
        TxtCredite.ForeColor = &HC0&
        LblCrediteOk.BackColor = &HFF&: LblCrediteOk = "Inválido"
    End If
    Set TblCons = Nothing
    If Mid(TxtCredite, 7, 5) = "00000" Then LblCrediteOk.BackColor = &HFF&: LblCrediteOk = "Inválido"
End Sub
Private Sub TxtEfetivar_GotFocus()
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "I" And (TxtEfetivar = "" Or Val(TxtEfetivar) = 0) Then
        TxtEfetivar = CStr(TblWorkEmp("Data"))
    End If
    TxtEfetivar.SelStart = 0
    TxtEfetivar.SelLength = Len(TxtEfetivar)
    TxtEfetivar.BackColor = &H80000016
End Sub
Private Sub TxtEfetivar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEfetivar_KeyPress(KeyAscii As Integer)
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
        If Opcao <> "G" Then
            SendKeys "{TAB}"
        Else
            Botao_Gravar
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEfetivar_LostFocus()
    TxtEfetivar.BackColor = &H80000005
    If Len(TxtEfetivar) <> 0 Then
        Set Foco = Me.TxtEfetivar
        MascTip = "##/##/####": MascCpo = TxtEfetivar: Mascara: TxtEfetivar = MascRet
    End If
End Sub
Private Sub TxtOkEfetivar_GotFocus()
    TxtOkEfetivar.SelStart = 0
    TxtOkEfetivar.SelLength = Len(TxtOkEfetivar)
    TxtOkEfetivar.BackColor = &H80000016
End Sub
Private Sub TxtOkEfetivar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkEfetivar_KeyPress(KeyAscii As Integer)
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
Private Sub TxtOkEfetivar_LostFocus()
    TxtOkEfetivar.BackColor = &H80000005
End Sub
Private Sub TxtOkEfetivado_GotFocus()
    TxtOkEfetivado.SelStart = 0
    TxtOkEfetivado.SelLength = Len(TxtOkEfetivado)
    TxtOkEfetivado.BackColor = &H80000016
End Sub
Private Sub TxtOkEfetivado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkEfetivado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtOkEfetivado_LostFocus()
    TxtOkEfetivado.BackColor = &H80000005
End Sub
Private Sub ChkTransf_Click()
    If ChkTransf.Value = 0 Then
        TxtBancoTransf = ""
        LblBancoTransfDescricao = ""
    End If
    DebCred
End Sub
Private Sub ChkTransf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub ChkTransf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtBancoTransf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBancoTransf.SelStart = 0
    TxtBancoTransf.SelLength = Len(TxtBancoTransf)
    TxtBancoTransf.BackColor = &H80000016
End Sub
Private Sub TxtBancoTransf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBancoTransf = ""
        FocoPoint = True
        Set Foco = Me.TxtBancoTransf
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoTransf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtBancoTransf <> "" Then
           TxtBancoTransf = MFormat(TxtBancoTransf, "###")
        Else
            ChkTransf.Value = 0
        End If
        DebCred
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBancoTransf_LostFocus()
    TxtBancoTransf.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBancoTransf) <> 0 Then
        MascTip = "###": MascCpo = TxtBancoTransf: Mascara: TxtBancoTransf = MascRet
        DescricaoBancoTransf
        ChkTransf.Value = 1
    End If
End Sub
Private Sub DescricaoBancoTransf()
    If TxtBancoTransf = "" Then Return
    If TxtBanco <> "" And TxtBancoTransf <> "" Then
        If TxtBanco = TxtBancoTransf Then
            Me.Hide
            MsgBox "Banco Transf Invalido", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtBancoTransf.SetFocus
            Exit Sub
        End If
    End If
    On Error Resume Next
    SQL = " SELECT Nome, Empresa FROM CadBanco WHERE Codigo = " + AspTip + TxtBancoTransf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBancoTransfDescricao.Caption = TblCons("Nome")
        If Not (TxtBancoTransf = "251" Or TxtBancoTransf >= "900") Then
            If TblCons("Empresa") <> TblWorkEmp("Empresa") Then
                Me.Hide
                MsgBox "Não Pertence a esta empresa", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                TxtBancoTransf.SetFocus
                Exit Sub
            End If
        End If
        DebCred
    Else
        LblBancoTransfDescricao.Caption = ""
        If TxtBancoTransf <> "" Then
            Me.Hide
            MsgBox "Banco Transf Não Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtBancoTransf.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConciliado_GotFocus()
    If Opcao = "I" And (TxtConciliado = "" Or Val(TxtConciliado) = 0) Then
        TxtConciliado = CStr(TblWorkEmp("Data"))
    End If
    TxtConciliado.SelStart = 0
    TxtConciliado.SelLength = Len(TxtConciliado)
    TxtConciliado.BackColor = &H80000016
End Sub
Private Sub TxtConciliado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConciliado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConciliado_LostFocus()
    TxtConciliado.BackColor = &H80000005
    If Len(TxtConciliado) <> 0 Then
        Set Foco = Me.TxtConciliado
        MascTip = "##/##/####": MascCpo = TxtConciliado: Mascara: TxtConciliado = MascRet
    End If
End Sub
Private Sub DebCred()
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "V" Then Exit Sub
    If Not (Opcao = "I" Or Opcao = "A" Or Opcao = "D" Or Opcao = "L" Or Opcao = "X") Then Exit Sub
    If MVal(TxtTipo) = 0 Then Exit Sub
    ContaBanco = ""
    ContaBancoTransf = ""
    ContaDebite = ""
    ContaCredite = ""
    If MVal(TxtBanco) <> 0 And MVal(TxtBancoTransf) <> 0 Then
        SQL = " SELECT Contabil FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            ContaBanco = TblCons("Contabil")
        End If
        Set TblCons = Nothing
        SQL = " SELECT Contabil FROM CadBanco WHERE Codigo = " + AspTip + TxtBancoTransf + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            ContaBancoTransf = TblCons("Contabil")
        End If
        Set TblCons = Nothing
        If TxtDC = "D" And TxtEstorno = "" Then
            TxtDebite = ContaBanco
            TxtCredite = ContaBancoTransf
        Else
            TxtDebite = ContaBancoTransf
            TxtCredite = ContaBanco
        End If
        DescricaoDebite
        DescricaoCredite
        Exit Sub
    End If
    If MVal(TxtBanco) <> 0 Then
        SQL = " SELECT Contabil FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            ContaBanco = TblCons("Contabil")
        End If
        Set TblCons = Nothing
    End If
    If MVal(TxtTipo) <> 0 Then
        SQL = " SELECT Debite,Credite,DCDefault FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipo + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If TxtDC = "D" And TxtEstorno = "" Then
               ContaDebite = ContaBanco
               ContaCredite = TblCons("Credite")
            Else
                ContaDebite = TblCons("Debite")
                ContaCredite = ContaBanco
            End If
        End If
    End If
    TxtCredite = Trim(ContaCredite)
    TxtDebite = Trim(ContaDebite)
    MascTip = "999999999999#": MascCpo = TxtDebite: Mascara: TxtDebite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtDebite: Mascara: TxtDebite = MascRet
    MascTip = "999999999999#": MascCpo = TxtCredite: Mascara: TxtCredite = Left(Trim(MascRet) + "000000000000", 12)
    MascTip = "###########-#": MascCpo = TxtCredite: Mascara: TxtCredite = MascRet
    DescricaoDebite
    DescricaoCredite
End Sub
Private Sub AjustarDCAtu()
    Screen.MousePointer = vbHourglass
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    '****************************************************************************************************************************
    SQL = " SELECT Count(*) FROM FinMovimento "
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    For A = 0 To 1
        Termometro(A).Visible = True
        Termometro(A).Min = 0
        Termometro(A).Max = TblFinMovimento(0)
    Next A
    Termometro(0).Value = 0
    Termometro(1).Value = TblFinMovimento(0)
    '****************************************************************************************************************************
    Set TblFinMovimento = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Registro FROM FinMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        TblFinMovimento.MoveFirst
        While Not (TblFinMovimento.EOF)
            Termometro(0).Value = Termometro(0).Value + 1
            Termometro(1).Value = Termometro(1).Value - 1
            Ler_Tabela
            DoEvents
            SQL = "UPDATE FinMovimento SET "
            SQL = SQL + "Debite = " + AspTip + TxtDebite + AspTip + " ,"
            SQL = SQL + "Credite = " + AspTip + TxtCredite + AspTip + " "
            SQL = SQL + "WHERE "
            SQL = SQL + "Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            TblFinMovimento.MoveNext
        Wend
    End If
    For A = 0 To 1
        Termometro(A).Visible = False
    Next A
    Limpa_Campos
    Screen.MousePointer = 0
End Sub
Private Sub AjustarTipoEntrada()
    Screen.MousePointer = vbHourglass
    Me.Show: DoEvents
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    SQL = " SELECT * FROM FinMovimento "
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
    SQL = SQL + " ORDER BY Registro"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        TblFinMovimento.MoveFirst
        While Not (TblFinMovimento.EOF)
            Proc = InStr(TblFinMovimento("Historico"), "PROC:")
            If Proc <> 0 Then
                Processo = Trim(Mid(TblFinMovimento("Historico"), Proc + 5, 9))
                Me.Caption = Processo + " " + TblFinMovimento("Registro")
                SQL = " SELECT TipoEntrada FROM CapProcesso "
                SQL = SQL + " WHERE "
                SQL = SQL + " Processo = " + AspTip + Processo + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    SQL = "UPDATE FinMovimento SET "
                    SQL = SQL + "TipoEntrada = " + AspTip + TblCons(0) + AspTip + " "
                    SQL = SQL + "WHERE "
                    SQL = SQL + "Registro = " + AspTip + TblFinMovimento("Registro") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                Else
                    MsgBox Processo + " " + TblFinMovimento("Registro"), vbExclamation, "Atenção !!!"
                End If
            End If
            TblFinMovimento.MoveNext
        Wend
    End If
    Screen.MousePointer = 0
    End
End Sub
Private Sub LocalizarDc()
    Desativa_Botao
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    Me.Hide
    Msg = MsgBox("GOSTARIA DE LOCALIZAR DÉBITOS E CREDITOS ZERADOS" + Chr(13) + Chr(13) + "DOS LANÇAMENTOS ENTRE :" + DataIni + " e " + DataFin + " ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If Msg = vbYes Then
        Ajustar = False
        Msg = MsgBox("GOSTARIA QUE O SISTEMA AJUSTE AUTOMATICAMENTE TODOS" + Chr(13) + Chr(13) + "OS DÉBITOS E CREDITOS DOS LANÇAMENTOS ZERADOS  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then Ajustar = True
        Screen.MousePointer = vbHourglass
        SQL = " SELECT * FROM FinMovimento" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND (   Debite  IS NULL" + Chr(13)
        SQL = SQL + " OR Credite IS NULL" + Chr(13)
        SQL = SQL + " OR SUBSTR(Debite,7,5)  = '00000'" + Chr(13)
        SQL = SQL + " OR SUBSTR(Credite,7,5) = '00000'" + Chr(13)
        SQL = SQL + " OR (SUBSTR(Debite,7,5) <> '00000'" + Chr(13)
        SQL = SQL + "     AND Debite NOT IN (SELECT Classificacao" + Chr(13)
        SQL = SQL + "                        FROM ContPlano" + Chr(13)
        SQL = SQL + "                        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + "    )" + Chr(13)
        SQL = SQL + " OR (SUBSTR(Credite,7,5) <> '00000'" + Chr(13)
        SQL = SQL + "     AND Credite NOT IN (SELECT Classificacao" + Chr(13)
        SQL = SQL + "                         FROM ContPlano" + Chr(13)
        SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        )" + Chr(13)
        SQL = SQL + "     )" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " ORDER BY Registro"
        Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
        If Not (TblFinMovimento.EOF) Then
            TblFinMovimento.MoveFirst
            While Not (TblFinMovimento.EOF)
                Ler_Tabela
                If Opcao <> "L" Then
                    Me.Hide
                End If
                Screen.MousePointer = 0
                MsgBox " CONTA INVÁLIDA   ...  " + Chr(13) + Chr(13) + "DEBITE ANTERIOR    : " + DebAnterior + Chr(13) + "CREDITE ANTERIOR : " + CreAnterior, vbExclamation, "Verifique  ! ! !  "
                'NAO USE DoEvents
                Screen.MousePointer = vbHourglass
                If Opcao <> "L" Then
                    Me.Show: DoEvents
                End If
                If Ajustar = True Then
                    DebCred
                    Gravar_Tabela
                End If
                TblFinMovimento.MoveNext
            Wend
        End If
        Screen.MousePointer = 0
    End If
    Me.Show: DoEvents
    Ativa_Botao
End Sub
Private Sub AjustaProcesso()
    SQL = " SELECT * FROM FinMovimento Order By Registro"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        TblFinMovimento.MoveFirst
        While Not (TblFinMovimento.EOF)
            Me.Caption = "Registro :" + TblFinMovimento("Registro")
            If InStr(TblFinMovimento("Historico"), "PROC:") <> 0 Then
                Processo = Mid(TblFinMovimento("Historico"), InStr(TblFinMovimento("Historico"), "PROC:") + 5, 9)
                Me.Caption = "Registro :" + TblFinMovimento("Registro") + "   Processo : " + Processo
                SQL = " SELECT Origem, VlrProcesso  FROM CapProcesso WHERE Processo = " + AspTip + Processo + AspTip
                Set TblConsPagar = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsPagar.EOF) Then
                    Origem = TblConsPagar("Origem")
                Else
                    Processo = ""
                    Origem = "99"
                End If
            Else
                Processo = ""
                Origem = "99"
            End If
            Set TblConsPagar = Nothing
            '********************************************************************************************************************
            SQL = "UPDATE FinMovimento Set" + Chr(13)
            SQL = SQL + "Processo = " + AspTip + Processo + AspTip + ", " + Chr(13)
            SQL = SQL + "Origem = " + AspTip + Origem + AspTip + "  " + Chr(13)
            SQL = SQL + " WHERE "
            SQL = SQL + " Registro =" + TblFinMovimento("Registro")
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblFinMovimento.MoveNext
        Wend
    End If
    Set TblFinMovimento = Nothing
    Unload Me
End Sub
Private Sub AjustaHistorico()
    SQL = " SELECT * FROM FinMovimento Order By Registro"
    Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
    If Not (TblFinMovimento.EOF) Then
        TblFinMovimento.MoveFirst
        While Not (TblFinMovimento.EOF)
            Me.Caption = "Registro :" + TblFinMovimento("Registro")
            If InStr(TblFinMovimento("Historico"), "PROC:") <> 0 Then
                Processo = Mid(TblFinMovimento("Historico"), InStr(TblFinMovimento("Historico"), "PROC:") + 5, 9)
                '****************************************************************************************************************
                Me.Caption = "Registro :" + TblFinMovimento("Registro") + "   Processo : " + Processo
                '****************************************************************************************************************
                SQL = " SELECT Fornecedor FROM CapProcesso WHERE Processo = " + AspTip + Processo + AspTip
                Set TblConsPagar = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsPagar.EOF) Then
                    SQL = " SELECT Razao FROM CadFornecedor WHERE Codigo = " + AspTip + TblConsPagar("Fornecedor") + AspTip
                    Set TblConsForn = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsForn.EOF) Then
                        Razao = TblConsForn("Razao")
                        '********************************************************************************************************
                        Historico = TblFinMovimento("Historico")
                        If InStr(Historico, Razao) = 0 Then
                            Historico = Replace(Historico, "Á", "A")
                            Historico = Replace(Historico, "  ", " ")
                            If InStr(Historico, "CAP - AGROPECUARIA E INDUSTRIAL LTDA") <> 0 Then
                                Historico = Replace(Historico, "CAP - AGROPECUARIA E INDUSTRIAL LTDA", Razao)
                            Else
                                Historico = TblFinMovimento("Historico") + "  " + Razao
                            End If
                            '****************************************************************************************************
                            SQL = "UPDATE FinMovimento Set" + Chr(13)
                            SQL = SQL + "Historico = " + AspTip + Historico + AspTip + " " + Chr(13)
                            SQL = SQL + " WHERE "
                            SQL = SQL + " Registro =" + TblFinMovimento("Registro")
                            AbreTabela.SqlSELECT (SQL)
                            '****************************************************************************************************
                        End If
                    End If
                End If
            End If
            Set TblConsPagar = Nothing
            TblFinMovimento.MoveNext
        Wend
    End If
    Set TblFinMovimento = Nothing
    Unload Me
End Sub
Private Sub TxtHistorico_DblClick()
    CarregaDocumento
End Sub
Private Sub CmdVer_Click()
    If FraDocumento.Visible = False Then
        CarregaDocumento
        CmdVer.Caption = "&FECHAR DOCUMENTOS"
    Else
        FraDocumento.Visible = False
        CmdVer.Caption = "&VER DOCUMENTOS"
    End If
End Sub
Private Sub ListaDoc_DblClick()
    FraDocumento.Visible = False
    TxtDocumento.SetFocus
End Sub
Private Sub CarregaDocumento()
    If Opcao = "C" Then Exit Sub
    If LblSistema = "PAGAR" Then
        CmdVer.Caption = "&FECHAR DOCUMENTOS"
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '************************************************************************************************************************
        LblListaDoc.Caption = UCase(" PROCESSO    GEMS  TIPO FORNECEDOR                             DOCUMENTO        VR.DOC.    VR.PROC.    VR.PAGO FAVORECIDO")
        '************************************************************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + "           SELECT C.Processo,C.GemRegistro,C.TipoPagamento, C.Fornecedor, F.Nome,  C.Especie, C.Documento,C.VlrDocumento, C.Vlrprocesso,  C.PagamentoValor ," + Chr(13)
        SQL = SQL + "           Decode(C.PagamentoFavorecido,'',F.Nome,C.PagamentoFavorecido) AS  PagamentoFavorecido" + Chr(13)
        SQL = SQL + "           FROM  CapProcesso C,CadFornecedor F" + Chr(13)
        SQL = SQL + "           WHERE C.Fornecedor = F.Codigo" + Chr(13)
        SQL = SQL + "           AND " + Chr(13)
        SQL = SQL + "              (" + Chr(13)
        SQL = SQL + "               C.PagamentoData = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + "               OR" + Chr(13)
        SQL = SQL + "               C.Cancelamento >= " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "           AND  (" + Chr(13)
        SQL = SQL + "                  C.PagamentoDocumento||" + AspTip + "-" + AspTip + "||C.PagamentoEspecie = " + AspTip + TxtDocumento + AspTip + Chr(13)
        SQL = SQL + "                  OR" + Chr(13)
        SQL = SQL + "                  C.PagamentoDocumento||" + AspTip + "-" + AspTip + "||C.PagamentoEspecie = " + AspTip + Replace(TxtDocumento, "RT", "EP") + AspTip + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + "           AND   C.PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + "           AND   C.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + "           AND   C.Financeiro IS NULL" + Chr(13)
        SQL = SQL + "           UNION ALL" + Chr(13)
        SQL = SQL + "           SELECT C.Processo,C.GemRegistro,C.TipoPagamento, C.Fornecedor, F.Nome,  C.Especie, C.Documento,C.VlrDocumento, C.Vlrprocesso,  C.PagamentoValor ," + Chr(13)
        SQL = SQL + "           Decode(C.PagamentoFavorecido,'',F.Nome,C.PagamentoFavorecido) AS  PagamentoFavorecido" + Chr(13)
        SQL = SQL + "           FROM  CapProcesso C,CadFornecedor F" + Chr(13)
        SQL = SQL + "           WHERE C.Fornecedor = F.Codigo" + Chr(13)
        SQL = SQL + "           AND   C.Financeiro  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + "           ORDER BY TipoPagamento,Fornecedor,Processo " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        TotDoc = 0: TotProc = 0: TotPgto = 0
        '************************************************************************************************************************
        TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
        '************************************************************************************************************************
        Ac = ""
        While Not (TblCons.EOF)
            '************************************************************************************************************************
            SQL = "UPDATE CapProcesso Set " + Chr(13)
            SQL = SQL + " Financeiro = " + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + " OkFinanceiro = " + MSqlStr("X") + " " + Chr(13)
            SQL = SQL + " WHERE Processo  = " + MSqlStr(TblCons("Processo")) + Chr(13)
            SQL = SQL + " AND   Financeiro  IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            If Ac = "" Then Ac = TblCons("TipoPagamento")
            If Ac <> TblCons("TipoPagamento") Then
                ListaDoc.AddItem (String(132, "-"))
                Ms = "        "
                Ms = Ms + "       "
                Ms = Ms + Space(41)
                Ms = Ms + "   "
                Ms = Ms + "TOTAL TIPO " + Ac + ": "
                MascTip = "9999.99#,##": MascCpo = TotDocTip: Mascara
                Ms = Ms + MascRet + " "
                MascTip = "9999.99#,##": MascCpo = TotProcTip: Mascara
                Ms = Ms + MascRet + " "
                MascTip = "9999.99#,##": MascCpo = TotPgtoTip: Mascara
                Ms = Ms + MascRet + " "
                ListaDoc.AddItem (Ms)
                Ac = TblCons("TipoPagamento")
                ListaDoc.AddItem (String(132, "-"))
                TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
            End If
            Ms = TblCons("Processo") + " " + Left(MNull(TblCons("GemRegistro")) + Space(8), 8) + " "
            Ms = Ms + TblCons("TipoPagamento") + " "
            Ms = Ms + TblCons("Fornecedor") + " "
            Ms = Ms + Left(Trim(TblCons("Nome")) + Space(31), 31) + " "
            Ms = Ms + TblCons("Especie") + " "
            Ms = Ms + Left(TblCons("Documento") + Space(8), 8) + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("VlrDocumento"): Mascara
            TotDoc = TotDoc + TblCons("VlrDocumento")
            TotDocTip = TotDocTip + TblCons("VlrDocumento")
            Ms = Ms + MascRet + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("VlrProcesso"): Mascara
            TotProc = TotProc + TblCons("VlrProcesso")
            TotProcTip = TotProcTip + TblCons("VlrProcesso")
            Ms = Ms + MascRet + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("PagamentoValor"): Mascara
            TotPgto = TotPgto + TblCons("PagamentoValor")
            TotPgtoTip = TotPgtoTip + TblCons("PagamentoValor")
            Ms = Ms + MascRet + " "
            Ms = Ms + TblCons("PagamentoFavorecido")
            ListaDoc.AddItem (Ms)
            TblCons.MoveNext
            OkPagar = True
        Wend
        ListaDoc.AddItem (String(132, "-"))
        Ms = "        "
        Ms = Ms + "       "
        Ms = Ms + Space(41)
        Ms = Ms + "   "
        Ms = Ms + "TOTAL TIPO " + Ac + "  "
        MascTip = "9999.99#,##": MascCpo = TotDocTip: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotProcTip: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotPgtoTip: Mascara
        Ms = Ms + MascRet + " "
        ListaDoc.AddItem (Ms)
        ListaDoc.AddItem (String(132, "-"))
        TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
        Ms = "        "
        Ms = Ms + "       "
        Ms = Ms + Space(41)
        Ms = Ms + "   "
        Ms = Ms + "TOTAL GERAL     "
        MascTip = "9999.99#,##": MascCpo = TotDoc: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotProc: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotPgto: Mascara
        Ms = Ms + MascRet + " "
        ListaDoc.AddItem (Ms)
        ListaDoc.AddItem (String(132, "-"))
        Set TblCons = Nothing
       '****************************************************************************************************************************
    End If
    If LblSistema = "CANC.PAGAR" Then
        CmdVer.Caption = "&FECHAR DOCUMENTOS"
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '************************************************************************************************************************
        LblListaDoc.Caption = UCase(" PROCESSO    GEMS  TIPO FORNECEDOR                             DOCUMENTO        VR.DOC.    VR.PROC.    VR.PAGO FAVORECIDO")
        '************************************************************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + "           SELECT C.Processo,C.GemRegistro,C.TipoPagamento, C.Fornecedor, F.Nome,  C.Especie, C.Documento,C.VlrDocumento, C.Vlrprocesso,  C.PagamentoValor ," + Chr(13)
        SQL = SQL + "           Decode(C.PagamentoFavorecido,'',F.Nome,C.PagamentoFavorecido) AS  PagamentoFavorecido" + Chr(13)
        SQL = SQL + "           FROM  CapProcesso C,CadFornecedor F" + Chr(13)
        SQL = SQL + "           WHERE C.Fornecedor = F.Codigo" + Chr(13)
        SQL = SQL + "           AND   C.Cancelamento = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + "           AND   C.PagamentoDocumento||" + AspTip + "-" + AspTip + "||C.PagamentoEspecie = " + AspTip + TxtDocumento + AspTip + Chr(13)
        SQL = SQL + "           AND   C.PagamentoBanco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + "           AND   C.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + "           AND   C.FinanceiroCanc IS NULL" + Chr(13)
        SQL = SQL + "           UNION ALL" + Chr(13)
        SQL = SQL + "           SELECT C.Processo,C.GemRegistro,C.TipoPagamento, C.Fornecedor, F.Nome,  C.Especie, C.Documento,C.VlrDocumento, C.Vlrprocesso,  C.PagamentoValor ," + Chr(13)
        SQL = SQL + "           Decode(C.PagamentoFavorecido,'',F.Nome,C.PagamentoFavorecido) AS  PagamentoFavorecido" + Chr(13)
        SQL = SQL + "           FROM  CapProcesso C,CadFornecedor F" + Chr(13)
        SQL = SQL + "           WHERE C.Fornecedor = F.Codigo" + Chr(13)
        SQL = SQL + "           AND   C.FinanceiroCanc  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + "           ORDER BY TipoPagamento,Fornecedor,Processo " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        TotDoc = 0: TotProc = 0: TotPgto = 0
        '************************************************************************************************************************
        TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
        '************************************************************************************************************************
        Ac = ""
        While Not (TblCons.EOF)
            '************************************************************************************************************************
            SQL = "UPDATE CapProcesso Set " + Chr(13)
            SQL = SQL + " FinanceiroCanc = " + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + " OkFinanceiro = " + MSqlStr("X") + " " + Chr(13)
            SQL = SQL + " WHERE Processo  = " + MSqlStr(TblCons("Processo")) + Chr(13)
            SQL = SQL + " AND   FinanceiroCanc  IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            If Ac = "" Then Ac = TblCons("TipoPagamento")
            If Ac <> TblCons("TipoPagamento") Then
                ListaDoc.AddItem (String(132, "-"))
                Ms = "        "
                Ms = Ms + "       "
                Ms = Ms + Space(41)
                Ms = Ms + "   "
                Ms = Ms + "TOTAL TIPO " + Ac + ": "
                MascTip = "9999.99#,##": MascCpo = TotDocTip: Mascara
                Ms = Ms + MascRet + " "
                MascTip = "9999.99#,##": MascCpo = TotProcTip: Mascara
                Ms = Ms + MascRet + " "
                MascTip = "9999.99#,##": MascCpo = TotPgtoTip: Mascara
                Ms = Ms + MascRet + " "
                ListaDoc.AddItem (Ms)
                Ac = TblCons("TipoPagamento")
                ListaDoc.AddItem (String(132, "-"))
                TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
            End If
            Ms = TblCons("Processo") + " " + Left(MNull(TblCons("GemRegistro")) + Space(8), 8) + " "
            Ms = Ms + TblCons("TipoPagamento") + " "
            Ms = Ms + TblCons("Fornecedor") + " "
            Ms = Ms + Left(Trim(TblCons("Nome")) + Space(31), 31) + " "
            Ms = Ms + TblCons("Especie") + " "
            Ms = Ms + Left(TblCons("Documento") + Space(8), 8) + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("VlrDocumento"): Mascara
            TotDoc = TotDoc + TblCons("VlrDocumento")
            TotDocTip = TotDocTip + TblCons("VlrDocumento")
            Ms = Ms + MascRet + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("VlrProcesso"): Mascara
            TotProc = TotProc + TblCons("VlrProcesso")
            TotProcTip = TotProcTip + TblCons("VlrProcesso")
            Ms = Ms + MascRet + " "
            MascTip = "9999.99#,##": MascCpo = TblCons("PagamentoValor"): Mascara
            TotPgto = TotPgto + TblCons("PagamentoValor")
            TotPgtoTip = TotPgtoTip + TblCons("PagamentoValor")
            Ms = Ms + MascRet + " "
            Ms = Ms + TblCons("PagamentoFavorecido")
            ListaDoc.AddItem (Ms)
            TblCons.MoveNext
            OkPagar = True
        Wend
        ListaDoc.AddItem (String(132, "-"))
        Ms = "        "
        Ms = Ms + "       "
        Ms = Ms + Space(41)
        Ms = Ms + "   "
        Ms = Ms + "TOTAL TIPO " + Ac + "  "
        MascTip = "9999.99#,##": MascCpo = TotDocTip: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotProcTip: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotPgtoTip: Mascara
        Ms = Ms + MascRet + " "
        ListaDoc.AddItem (Ms)
        ListaDoc.AddItem (String(132, "-"))
        TotDocTip = 0: TotProcTip = 0: TotPgtoTip = 0
        Ms = "        "
        Ms = Ms + "       "
        Ms = Ms + Space(41)
        Ms = Ms + "   "
        Ms = Ms + "TOTAL GERAL     "
        MascTip = "9999.99#,##": MascCpo = TotDoc: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotProc: Mascara
        Ms = Ms + MascRet + " "
        MascTip = "9999.99#,##": MascCpo = TotPgto: Mascara
        Ms = Ms + MascRet + " "
        ListaDoc.AddItem (Ms)
        ListaDoc.AddItem (String(132, "-"))
        Set TblCons = Nothing
       '****************************************************************************************************************************
    End If
    If LblSistema = "RECEBER" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '****************************************************************************************************************************
        LblListaDoc.Caption = UCase("  REGISTRO DOCUMENTO  TIPO CLIENTE                               LOCAL   VR.RECEBIDO    VR.DOCUMENTO      DIFERENÇA J/D")
        '************************************************************************************************************************
        SQL = " SELECT * FROM ("
        SQL = SQL + " SELECT R.Registro AS  Registro, R.Cliente AS  Cliente,C.Nome AS  Nome ,R.Especie AS  Especie , R.Documento AS  Documento , R.TipoRecebimento , L.Banco AS  PagamentoBanco , R.Pagamento AS  Pagamento,R.Local, R.ValorPago  AS  ValorPago  , R.Valor  AS  Valor " + Chr(13)
        SQL = SQL + " FROM RecDocumento R,CadLocCobranca L,CadCliente C" + Chr(13)
        SQL = SQL + " WHERE R.Local = L.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Cliente = C.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Pagamento = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   L.Banco = " + MSqlStr(TxtBanco) + Chr(13)
        SQL = SQL + " AND   R.Financeiro IS NULL" + Chr(13)
        SQL = SQL + " UNION ALL"
        SQL = SQL + " SELECT R.Registro AS  Registro, R.Cliente AS  Cliente,C.Nome AS  Nome ,R.Especie AS  Especie , R.Documento AS  Documento , R.TipoRecebimento , L.Banco AS  PagamentoBanco , R.Pagamento AS  Pagamento,R.Local, R.ValorPago  AS  ValorPago  , R.Valor  AS  Valor " + Chr(13)
        SQL = SQL + " FROM RecDocumento R,CadLocCobranca L,CadCliente C" + Chr(13)
        SQL = SQL + " WHERE R.Local = L.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Cliente = C.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + "       )"
        SQL = SQL + " ORDER BY " + Chr(13)
        SQL = SQL + " Local, TipoRecebimento"
        Set TblConsRec = AbreTabela.SqlSELECT(SQL)
        While Not (TblConsRec.EOF)
            '************************************************************************************************************************
            SQL = "UPDATE RecDocumento Set " + Chr(13)
            SQL = SQL + " Financeiro = " + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + " FinanceiroOk = " + MSqlStr("X") + " " + Chr(13)
            SQL = SQL + " WHERE Registro  = " + MSqlStr(TblConsRec("Registro")) + Chr(13)
            SQL = SQL + " AND   Financeiro  IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            If TblConsRec("ValorPago") > TblConsRec("ValorPago") Then
                '************************************************************************************************************************
                SQL = "UPDATE RecDocumento Set " + Chr(13)
                SQL = SQL + " FinanceiroJur = " + MSqlStr(TxtRegistro) + "," + Chr(13)
                SQL = SQL + " FinanceiroOk = " + MSqlStr("X") + " " + Chr(13)
                SQL = SQL + " WHERE Registro  = " + MSqlStr(TblConsRec("Registro")) + Chr(13)
                SQL = SQL + " AND   Financeiro  IS NULL"
                AbreTabela.SqlSELECT (SQL)
            End If
            '************************************************************************************************************************
           If Ac <> CStr(TblConsRec("TipoRecebimento")) Then
               Ac = CStr(TblConsRec("TipoRecebimento"))
                TotDocTip = 0: TotPgtoTip = 0
                TotJurTip = 0: TotDesTip = 0
                TotDoc = 0: TotPgto = 0
                TotJur = 0: TotDes = 0
            End If
            '********************************************************************************************************************
            Ms = "   " + TblConsRec("Registro") + " "
            Ms = Ms + TblConsRec("Especie") + " "
            Ms = Ms + Left(TblConsRec("Documento") + Space(8), 8) + " "
            Ms = Ms + TblConsRec("TipoRecebimento") + " "
            Ms = Ms + TblConsRec("Cliente") + " "
            Ms = Ms + Left(Trim(TblConsRec("Nome")) + Space(31), 31) + " "
            Ms = Ms + TblConsRec("Local") + " "
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("ValorPago"): Mascara
            Ms = Ms + MascRet + " "
            TotDoc = TotDoc + TblConsRec("ValorPago")
            TotDocTip = TotDocTip + TblConsRec("ValorPago")
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("Valor"): Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = Abs(TblConsRec("ValorPago") - TblConsRec("Valor")): Mascara
            Ms = Ms + MascRet + " "
            If TblConsRec("ValorPago") > TblConsRec("Valor") Then
               TotJurTip = TotJurTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotJur = TotJur + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "J"
            End If
            If TblConsRec("ValorPago") < TblConsRec("Valor") Then
               TotDesTip = TotDesTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotDes = TotDes + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "D"
            End If
            TotPgto = TotPgto + TblConsRec("Valor")
            TotPgtoTip = TotPgtoTip + TblConsRec("Valor")
            ListaDoc.AddItem (Ms)
            TblConsRec.MoveNext
        Wend
        Set TblConsRec = Nothing
        If TotPgtoTip <> 0 Then
            ListaDoc.AddItem (String(132, "-"))
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL TIPO " + Ac + ": "
            MascTip = "99999999.99#,##": MascCpo = TotDocTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgtoTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJurTip: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDesTip: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
        If TotPgto <> 0 Then
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL GERAL   : "
            MascTip = "99999999.99#,##": MascCpo = TotDoc: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgto: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJur: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDes: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
    End If
    If LblSistema = "REC.JUROS" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '************************************************************************************************************************
        LblListaDoc.Caption = UCase("  REGISTRO DOCUMENTO  TIPO CLIENTE                               LOCAL   VR.RECEBIDO    VR.DOCUMENTO      DIFERENÇA J/D")
        '************************************************************************************************************************
        SQL = " SELECT R.Registro AS  Registro, R.Cliente AS  Cliente,C.Nome AS  Nome ,R.Especie AS  Especie , R.Documento AS  Documento , R.TipoRecebimento , L.Banco AS  PagamentoBanco , R.Pagamento AS  Pagamento,R.Local, R.ValorPago  AS  ValorPago  , R.Valor  AS  Valor " + Chr(13)
        SQL = SQL + " FROM RecDocumento R,CadLocCobranca L,CadCliente C" + Chr(13)
        SQL = SQL + " WHERE R.Local = L.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Cliente = C.Codigo " + Chr(13)
        SQL = SQL + " AND   R.FinanceiroJur  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " ORDER BY " + Chr(13)
        SQL = SQL + " R.Local, R.TipoRecebimento"
        Set TblConsRec = AbreTabela.SqlSELECT(SQL)
        While Not (TblConsRec.EOF)
           If Ac <> CStr(TblConsRec("TipoRecebimento")) Then
               Ac = CStr(TblConsRec("TipoRecebimento"))
                TotDocTip = 0: TotPgtoTip = 0
                TotJurTip = 0: TotDesTip = 0
                TotDoc = 0: TotPgto = 0
                TotJur = 0: TotDes = 0
            End If
            '********************************************************************************************************************
            Ms = "   " + TblConsRec("Registro") + " "
            Ms = Ms + TblConsRec("Especie") + " "
            Ms = Ms + Left(TblConsRec("Documento") + Space(8), 8) + " "
            Ms = Ms + TblConsRec("TipoRecebimento") + " "
            Ms = Ms + TblConsRec("Cliente") + " "
            Ms = Ms + Left(Trim(TblConsRec("Nome")) + Space(31), 31) + " "
            Ms = Ms + TblConsRec("Local") + " "
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("ValorPago"): Mascara
            Ms = Ms + MascRet + " "
            TotDoc = TotDoc + TblConsRec("ValorPago")
            TotDocTip = TotDocTip + TblConsRec("ValorPago")
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("Valor"): Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = Abs(TblConsRec("ValorPago") - TblConsRec("Valor")): Mascara
            Ms = Ms + MascRet + " "
            If TblConsRec("ValorPago") > TblConsRec("Valor") Then
               TotJurTip = TotJurTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotJur = TotJur + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "J"
            End If
            If TblConsRec("ValorPago") < TblConsRec("Valor") Then
               TotDesTip = TotDesTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotDes = TotDes + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "D"
            End If
            TotPgto = TotPgto + TblConsRec("Valor")
            TotPgtoTip = TotPgtoTip + TblConsRec("Valor")
            ListaDoc.AddItem (Ms)
            TblConsRec.MoveNext
        Wend
        Set TblConsRec = Nothing
        If TotPgtoTip <> 0 Then
            ListaDoc.AddItem (String(132, "-"))
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL TIPO " + Ac + ": "
            MascTip = "99999999.99#,##": MascCpo = TotDocTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgtoTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJurTip: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDesTip: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
        If TotPgto <> 0 Then
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL GERAL   : "
            MascTip = "99999999.99#,##": MascCpo = TotDoc: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgto: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJur: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDes: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
    End If
    If LblSistema = "REC.DESC" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '************************************************************************************************************************
        LblListaDoc.Caption = UCase("  REGISTRO DOCUMENTO  TIPO CLIENTE                               LOCAL   VR.RECEBIDO    VR.DOCUMENTO      DIFERENÇA J/D")
        '************************************************************************************************************************
        SQL = " SELECT R.Registro AS  Registro, R.Cliente AS  Cliente,C.Nome AS  Nome ,R.Especie AS  Especie , R.Documento AS  Documento , R.TipoRecebimento , L.Banco AS  PagamentoBanco , R.Pagamento AS  Pagamento,R.Local, R.ValorPago  AS  ValorPago  , R.Valor  AS  Valor " + Chr(13)
        SQL = SQL + " FROM RecDocumento R,CadLocCobranca L,CadCliente C" + Chr(13)
        SQL = SQL + " WHERE R.Local = L.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Cliente = C.Codigo " + Chr(13)
        SQL = SQL + " AND   R.FinanceiroJur  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " ORDER BY " + Chr(13)
        SQL = SQL + " R.Local, R.TipoRecebimento"
        Set TblConsRec = AbreTabela.SqlSELECT(SQL)
        While Not (TblConsRec.EOF)
           If Ac <> CStr(TblConsRec("TipoRecebimento")) Then
               Ac = CStr(TblConsRec("TipoRecebimento"))
                TotDocTip = 0: TotPgtoTip = 0
                TotJurTip = 0: TotDesTip = 0
                TotDoc = 0: TotPgto = 0
                TotJur = 0: TotDes = 0
            End If
            '********************************************************************************************************************
            Ms = "   " + TblConsRec("Registro") + " "
            Ms = Ms + TblConsRec("Especie") + " "
            Ms = Ms + Left(TblConsRec("Documento") + Space(8), 8) + " "
            Ms = Ms + TblConsRec("TipoRecebimento") + " "
            Ms = Ms + TblConsRec("Cliente") + " "
            Ms = Ms + Left(Trim(TblConsRec("Nome")) + Space(31), 31) + " "
            Ms = Ms + TblConsRec("Local") + " "
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("ValorPago"): Mascara
            Ms = Ms + MascRet + " "
            TotDoc = TotDoc + TblConsRec("ValorPago")
            TotDocTip = TotDocTip + TblConsRec("ValorPago")
            MascTip = "99999999.99#,##": MascCpo = TblConsRec("Valor"): Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = Abs(TblConsRec("ValorPago") - TblConsRec("Valor")): Mascara
            Ms = Ms + MascRet + " "
            If TblConsRec("ValorPago") > TblConsRec("Valor") Then
               TotJurTip = TotJurTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotJur = TotJur + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "J"
            End If
            If TblConsRec("ValorPago") < TblConsRec("Valor") Then
               TotDesTip = TotDesTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               TotDes = TotDes + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
               Ms = Ms + "D"
            End If
            TotPgto = TotPgto + TblConsRec("Valor")
            TotPgtoTip = TotPgtoTip + TblConsRec("Valor")
            ListaDoc.AddItem (Ms)
            TblConsRec.MoveNext
        Wend
        Set TblConsRec = Nothing
        If TotPgtoTip <> 0 Then
            ListaDoc.AddItem (String(132, "-"))
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL TIPO " + Ac + ": "
            MascTip = "99999999.99#,##": MascCpo = TotDocTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgtoTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJurTip: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDesTip: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
        If TotPgto <> 0 Then
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL GERAL   : "
            MascTip = "99999999.99#,##": MascCpo = TotDoc: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgto: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJur: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDes: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
    End If
    If LblSistema = "COBRANÇA" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        LblListaDoc.Caption = UCase(" REGISTRO   DOCUMENTO  BCO AGENCIA EMPRESA  ENTRADA   EMISSÃO   VENCTO   DEPOSITO         VALOR  CARTÃO LOCAL   FICHA")
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
        SQL = " SELECT * FROM CobDoc " + Chr(13)
        SQL = SQL + " WHERE   FinanceiroReg = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Total = 0
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " "
                Ms = Ms + MLeftSt(MNull(TblCons("Documento")), 8) + " "
                Ms = Ms + MLeftSt(MNull(TblCons("Especie")), 2) + " "
                Ms = Ms + TblCons("Banco") + " "
                Ms = Ms + TblCons("Agencia") + "   "
                Ms = Ms + TblCons("Loja") + "    "
                Ms = Ms + Format(TblCons("Entrada"), "DD/MM/YY") + "  "
                Ms = Ms + Format(TblCons("Emissao"), "DD/MM/YY") + "  "
                Ms = Ms + Format(TblCons("Vencimento"), "DD/MM/YY") + "  "
                Ms = Ms + Format(TblCons("Deposito"), "DD/MM/YY") + "    "
                Ms = Ms + MFormat(TblCons("Valor"), "9999999#,##") + " "
                Ms = Ms + TblCons("Cartao") + " "
                Ms = Ms + TblCons("Cobrador") + " "
                 s = Ms + TblCons("Ficha")
                ListaDoc.AddItem (Ms)
                Total = Total + TblCons("Valor")
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
        ListaDoc.AddItem ("                                                                               TOTAL " + MFormat(Total, "9999999#,##"))
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
    End If
    If LblSistema = "CARTAO" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        LblListaDoc.Caption = UCase("   REG  OP POS CARTÃO                         EMPRESA  ENTRADA   EMISSÃO  VENCTO RECEBIMTO       VR.BRUTO VR.RECEBIDO")
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
        SQL = " SELECT * FROM CccCartao " + Chr(13)
        SQL = SQL + " WHERE   Financeiro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Total = 0
        TotalLiq = 0
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " "
                Ms = Ms + TblCons("Operadora") + " "
                Ms = Ms + MLeftSt(MNull(TblCons("Pos")), 3) + " "
                Ms = Ms + MLeftSt(MNull(TblCons("Cartao")), 32) + "  "
                Ms = Ms + TblCons("Loja") + "    "
                Ms = Ms + Format(TblCons("Entrada"), "DD/MM/YY") + " "
                Ms = Ms + Format(TblCons("Emissao"), "DD/MM/YY") + " "
                Ms = Ms + Format(TblCons("Vencimento"), "DD/MM/YY") + " "
                Ms = Ms + Format(TblCons("Recebimento"), "DD/MM/YY") + "    "
                Ms = Ms + MFormat(TblCons("Valor"), "9999999#,##") + " "
                Ms = Ms + MFormat(TblCons("Liquido"), "9999999#,##") + " "
                ListaDoc.AddItem (Ms)
                Total = Total + TblCons("Valor")
                TotalLiq = TotalLiq + TblCons("Liquido")
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
        ListaDoc.AddItem ("COMISSOES/DESCONTOS-R$ " + MFormat(Total - TotalLiq, "99999.99#,##") + "                                                     TOTAL " + MFormat(Total, "9999999#,##") + MFormat(TotalLiq, "99999999#,##"))
        ListaDoc.AddItem ("----------------------------------------------------------------------------------------------------------------------------------------")
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If LblSistema = "CARTEIRA" Then
        FraDocumento.Visible = True
        Screen.MousePointer = vbHourglass
        ListaDoc.Clear
        '****************************************************************************************************************************
        LblListaDoc.Caption = UCase("  REGISTRO DOCUMENTO  TIPO DEVEDOR                               LOCAL   VR.RECEBIDO    VR.DOCUMENTO      DIFERENÇA J/D")
        '************************************************************************************************************************
        SQL = " SELECT R.Registro AS  Registro, R.Devedor AS  Devedor,C.Nome AS  Nome ,R.Especie AS  Especie , R.Documento AS  Documento , R.TipoRecebimento , L.Banco AS  PagamentoBanco , R.Pagamento AS  Pagamento,R.Local, R.ValorPago  AS  ValorPago  , R.Valor  AS  Valor " + Chr(13)
        SQL = SQL + " FROM CartDocumento R,CadLocCobranca L,CadDestinatario C" + Chr(13)
        SQL = SQL + " WHERE R.Local = L.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Devedor = C.Codigo " + Chr(13)
        SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " ORDER BY R.Registro"
        Set TblConsRec = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsRec.EOF) Then
            TblConsRec.MoveFirst
            While Not (TblConsRec.EOF)
                '********************************************************************************************************************
                Ms = "   " + TblConsRec("Registro") + " "
                Ms = Ms + TblConsRec("Especie") + " "
                Ms = Ms + Left(TblConsRec("Documento") + Space(8), 8) + " "
                Ms = Ms + TblConsRec("TipoRecebimento") + " "
                Ms = Ms + TblConsRec("Devedor") + " "
                Ms = Ms + Left(Trim(TblConsRec("Nome")) + Space(31), 31) + " "
                Ms = Ms + TblConsRec("Local") + " "
                MascTip = "99999999.99#,##": MascCpo = TblConsRec("ValorPago"): Mascara
                Ms = Ms + MascRet + " "
                TotDoc = TotDoc + TblConsRec("ValorPago")
                TotDocTip = TotDocTip + TblConsRec("ValorPago")
                MascTip = "99999999.99#,##": MascCpo = TblConsRec("Valor"): Mascara
                Ms = Ms + MascRet + " "
                MascTip = "99999999.99#,##": MascCpo = Abs(TblConsRec("ValorPago") - TblConsRec("Valor")): Mascara
                Ms = Ms + MascRet + " "
                If TblConsRec("ValorPago") > TblConsRec("Valor") Then
                   TotJurTip = TotJurTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
                   TotJur = TotJur + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
                   Ms = Ms + "J"
                End If
                If TblConsRec("ValorPago") < TblConsRec("Valor") Then
                   TotDesTip = TotDesTip + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
                   TotDes = TotDes + Abs(TblConsRec("ValorPago") - TblConsRec("Valor"))
                   Ms = Ms + "D"
                End If
                TotPgto = TotPgto + TblConsRec("Valor")
                TotPgtoTip = TotPgtoTip + TblConsRec("Valor")
                ListaDoc.AddItem (Ms)
                TblConsRec.MoveNext
            Wend
        End If
        Set TblConsRec = Nothing
        If TotPgtoTip <> 0 Then
            ListaDoc.AddItem (String(132, "-"))
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL TIPO " + Ac + " :   "
            MascTip = "99999999.99#,##": MascCpo = TotDocTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgtoTip: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJurTip: Mascara
            Ms = Ms + MascRet + " J"
          '  ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDesTip: Mascara
            Ms = Space(101) + MascRet + " D"
          '  ListaDoc.AddItem (Ms)
          '  ListaDoc.AddItem (String(132, "-"))
        End If
        If TotPgto <> 0 Then
            Ms = "        "
            Ms = Ms + "    "
            Ms = Ms + Space(41)
            Ms = Ms + "TOTAL GERAL   : "
            MascTip = "99999999.99#,##": MascCpo = TotDoc: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotPgto: Mascara
            Ms = Ms + MascRet + " "
            MascTip = "99999999.99#,##": MascCpo = TotJur: Mascara
            Ms = Ms + MascRet + " J"
            ListaDoc.AddItem (Ms)
            MascTip = "99999999.99#,##": MascCpo = TotDes: Mascara
            Ms = Space(101) + MascRet + " D"
            ListaDoc.AddItem (Ms)
            ListaDoc.AddItem (String(132, "-"))
        End If
    End If

    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    ControlFormOk = False
    SQL = " SELECT MAX(Registro) AS  Registro FROM FinMovimentoReg"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Registro") > 100 Then
        MascTip = "######": MascCpo = TblCons("Registro") - 100: Mascara
        RegIni = MascRet
    Else
        RegIni = "000001"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DELETE FinMovimentoReg  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro >=" + AspTip + RegIni + AspTip
    SQL = SQL + " AND "
    SQL = SQL + " Registro NOT IN (SELECT Registro FROM FinMovimento)"
    SQL = SQL + " AND "
    SQL = SQL + " Usuario =" + AspTip + UsuarioOracle + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE FinMovimentoUso WHERE Usuario = '" + UsuarioOracle + "'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub


