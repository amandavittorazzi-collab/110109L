VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadProdutoReceita 
   Caption         =   "Cadastro de Receitas e Tabelas Nutricionais"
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
   Icon            =   "frmCadProdutoReceita.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPadrao 
      Height          =   5895
      Left            =   30
      TabIndex        =   0
      Top             =   450
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4600
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   8123
         _Version        =   393216
         Tab             =   1
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "frmCadProdutoReceita.frx":030A
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame1"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Valores Nutricionais"
         TabPicture(1)   =   "frmCadProdutoReceita.frx":0326
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "SSFrame1"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Receita"
         TabPicture(2)   =   "frmCadProdutoReceita.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame3"
         Tab(2).ControlCount=   1
         Begin VB.Frame Frame3 
            Height          =   4200
            Left            =   -74950
            TabIndex        =   71
            Top             =   310
            Width           =   11100
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   13
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   85
               Top             =   3390
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   11
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   83
               Top             =   2895
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   12
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   84
               Top             =   3135
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   10
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   82
               Top             =   2640
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   9
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   81
               Top             =   2385
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   15
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   87
               Top             =   3885
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   14
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   86
               Top             =   3645
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   5
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   77
               Top             =   1395
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   4
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   76
               Top             =   1140
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   3
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   75
               Top             =   885
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   2
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   74
               Top             =   645
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   1
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   73
               Top             =   390
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   7
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   79
               Top             =   1890
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   6
               Left            =   2000
               MaxLength       =   55
               TabIndex        =   78
               Top             =   1635
               Width           =   6700
            End
            Begin VB.TextBox TxtLinha 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   8
               Left            =   2000
               MaxLength       =   35
               TabIndex        =   80
               Top             =   2145
               Width           =   6700
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ETIQUETA GRANDE"
               Height          =   210
               Left            =   9330
               TabIndex        =   105
               Top             =   4000
               Width           =   1425
            End
            Begin VB.Label LblGra 
               BackColor       =   &H00C0FFC0&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   3
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1100
               Left            =   9200
               TabIndex        =   104
               Top             =   2850
               Width           =   1700
            End
            Begin VB.Line Line6 
               X1              =   9150
               X2              =   10860
               Y1              =   4000
               Y2              =   4000
            End
            Begin VB.Line Line5 
               X1              =   9150
               X2              =   9150
               Y1              =   2910
               Y2              =   3960
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ETIQUETA MÉDIA"
               Height          =   210
               Left            =   9360
               TabIndex        =   103
               Top             =   2450
               Width           =   1245
            End
            Begin VB.Label LblMed 
               BackColor       =   &H00C0FFFF&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   3
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   750
               Left            =   9200
               TabIndex        =   102
               Top             =   1570
               Width           =   1700
            End
            Begin VB.Line Line4 
               X1              =   9150
               X2              =   10890
               Y1              =   2400
               Y2              =   2400
            End
            Begin VB.Line Line3 
               X1              =   9150
               X2              =   9150
               Y1              =   1650
               Y2              =   2700
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ETIQUETA PEQUENA"
               Height          =   210
               Left            =   9330
               TabIndex        =   101
               Top             =   1080
               Width           =   1500
            End
            Begin VB.Label LblPeq 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   3
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   400
               Left            =   9200
               TabIndex        =   100
               Top             =   450
               Width           =   1700
            End
            Begin VB.Line Line2 
               X1              =   9150
               X2              =   10860
               Y1              =   900
               Y2              =   900
            End
            Begin VB.Line Line1 
               X1              =   9150
               X2              =   9150
               Y1              =   420
               Y2              =   1470
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Receita:"
               Height          =   210
               Left            =   1995
               TabIndex        =   72
               Top             =   150
               Width           =   585
            End
         End
         Begin VB.Frame Frame1 
            Height          =   4200
            Left            =   -74950
            TabIndex        =   2
            Top             =   310
            Width           =   11100
            Begin VB.TextBox TxtNaoEnviar 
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
               Left            =   3390
               TabIndex        =   14
               Top             =   3000
               Width           =   285
            End
            Begin VB.TextBox TxtCodigo 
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
               Left            =   2700
               MaxLength       =   7
               TabIndex        =   4
               Top             =   950
               Width           =   900
            End
            Begin VB.TextBox TxtProduto 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   2700
               MaxLength       =   22
               TabIndex        =   8
               Top             =   1500
               Width           =   2835
            End
            Begin VB.TextBox TxtTipo 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   9100
               MaxLength       =   1
               TabIndex        =   10
               Top             =   1500
               Width           =   315
            End
            Begin VB.TextBox TxtObservacao 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   2700
               MaxLength       =   50
               TabIndex        =   12
               Top             =   2300
               Width           =   6735
            End
            Begin VB.TextBox TxtPadrao 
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
               Left            =   8500
               MaxLength       =   7
               TabIndex        =   6
               Top             =   950
               Width           =   900
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "Não enviar para a Balança :"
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
               Left            =   900
               TabIndex        =   13
               Top             =   3000
               Width           =   2145
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "&Código do Produto :"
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
               Left            =   900
               TabIndex        =   3
               Top             =   950
               Width           =   1635
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "&Produto:"
               Height          =   210
               Left            =   900
               TabIndex        =   7
               Top             =   1500
               Width           =   600
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo"
               Height          =   210
               Left            =   8500
               TabIndex        =   9
               Top             =   1500
               Width           =   300
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "&Observação:"
               Height          =   210
               Left            =   900
               TabIndex        =   11
               Top             =   2300
               Width           =   945
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Código Padrão da Receita :"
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
               Left            =   6000
               TabIndex        =   5
               Top             =   950
               Width           =   2175
            End
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   4200
            Left            =   50
            TabIndex        =   15
            Top             =   310
            Width           =   11100
            _Version        =   65536
            _ExtentX        =   19579
            _ExtentY        =   7408
            _StockProps     =   14
            ForeColor       =   192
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
            Begin VB.Frame FraToledo 
               Caption         =   "Instruções para preenchimento da Porção para Balanças Toledo"
               Height          =   4005
               Left            =   10020
               TabIndex        =   107
               Top             =   2970
               Width           =   10215
               Begin VB.ListBox ListaToledo 
                  BackColor       =   &H80000018&
                  BeginProperty Font 
                     Name            =   "Lucida Console"
                     Size            =   14.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   3195
                  Left            =   210
                  TabIndex        =   109
                  Top             =   300
                  Width           =   9705
               End
               Begin VB.CommandButton CmdToledo 
                  Caption         =   "Fechar as Instrução para Balança Toledo"
                  Height          =   255
                  Index           =   1
                  Left            =   210
                  TabIndex        =   108
                  Top             =   3600
                  Width           =   9735
               End
            End
            Begin VB.CommandButton CmdToledo 
               Caption         =   "Abrir as Instrução para Balança Toledo"
               Height          =   255
               Index           =   0
               Left            =   6120
               TabIndex        =   106
               Top             =   450
               Width           =   4545
            End
            Begin VB.TextBox TxtColesterol 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   49
               Top             =   1350
               Width           =   1000
            End
            Begin VB.TextBox TxtVdcolesterol 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9500
               TabIndex        =   51
               Top             =   1350
               Width           =   900
            End
            Begin VB.TextBox TxtFibraalimentar 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   53
               Top             =   1650
               Width           =   1000
            End
            Begin VB.TextBox TxtVdfibraalimentar 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9500
               TabIndex        =   55
               Top             =   1650
               Width           =   900
            End
            Begin VB.TextBox TxtCalcio 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   57
               Top             =   1950
               Width           =   1000
            End
            Begin VB.TextBox TxtVdcalcio 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9500
               TabIndex        =   59
               Top             =   1950
               Width           =   900
            End
            Begin VB.TextBox TxtFerro 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   61
               Top             =   2250
               Width           =   1000
            End
            Begin VB.TextBox TxtVdferro 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9500
               TabIndex        =   63
               Top             =   2250
               Width           =   900
            End
            Begin VB.TextBox TxtVdsodio 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9500
               TabIndex        =   67
               Top             =   2550
               Width           =   900
            End
            Begin VB.TextBox TxtBaseado 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   69
               Top             =   2850
               Width           =   1000
            End
            Begin VB.TextBox TxtPorcao 
               Height          =   315
               Left            =   2500
               MaxLength       =   35
               TabIndex        =   17
               Top             =   450
               Width           =   3435
            End
            Begin VB.TextBox TxtGorduraTrans 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   42
               Top             =   2880
               Width           =   1000
            End
            Begin VB.TextBox TxtVdgorduraTrans 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   44
               Top             =   2880
               Width           =   900
            End
            Begin VB.TextBox TxtSodio 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7300
               TabIndex        =   65
               Top             =   2550
               Width           =   1000
            End
            Begin VB.TextBox TxtVdgordurasaturada 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   40
               Top             =   2580
               Width           =   900
            End
            Begin VB.TextBox TxtGordurasaturada 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   38
               Top             =   2580
               Width           =   1000
            End
            Begin VB.TextBox TxtVdgordura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   36
               Top             =   2280
               Width           =   900
            End
            Begin VB.TextBox TxtGordura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   34
               Top             =   2280
               Width           =   1000
            End
            Begin VB.TextBox TxtVdproteina 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   32
               Top             =   1980
               Width           =   900
            End
            Begin VB.TextBox TxtProteina 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   30
               Top             =   1980
               Width           =   1000
            End
            Begin VB.TextBox TxtVdcarboidrato 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   28
               Top             =   1680
               Width           =   900
            End
            Begin VB.TextBox TxtCarboidrato 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   26
               Top             =   1680
               Width           =   1000
            End
            Begin VB.TextBox TxtVdcalorico 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4300
               TabIndex        =   24
               Top             =   1380
               Width           =   900
            End
            Begin VB.TextBox TxtVrcalorico 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2500
               TabIndex        =   22
               Top             =   1380
               Width           =   1000
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "Na Porção"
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
               Height          =   210
               Left            =   7400
               TabIndex        =   46
               Top             =   1110
               Width           =   810
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "% Valor Diario"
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
               Height          =   210
               Left            =   9300
               TabIndex        =   47
               Top             =   1125
               Width           =   1125
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               Caption         =   "Nutriente"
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
               Height          =   210
               Left            =   5940
               TabIndex        =   45
               Top             =   1110
               Width           =   765
            End
            Begin VB.Label LblVdproteina 
               AutoSize        =   -1  'True
               Caption         =   "Na Porção"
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
               Height          =   210
               Left            =   2600
               TabIndex        =   19
               Top             =   1125
               Width           =   810
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "% Valor Diario"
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
               Height          =   210
               Left            =   4100
               TabIndex        =   20
               Top             =   1140
               Width           =   1125
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Nutriente"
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
               Height          =   210
               Left            =   800
               TabIndex        =   18
               Top             =   1125
               Width           =   765
            End
            Begin VB.Label LblVdcalorico 
               AutoSize        =   -1  'True
               Caption         =   "&Calorias :"
               Height          =   210
               Left            =   800
               TabIndex        =   21
               Top             =   1380
               Width           =   675
            End
            Begin VB.Label LblCarboidrato 
               AutoSize        =   -1  'True
               Caption         =   "&Carboidrato :"
               Height          =   210
               Left            =   800
               TabIndex        =   25
               Top             =   1680
               Width           =   930
            End
            Begin VB.Label LblProteina 
               AutoSize        =   -1  'True
               Caption         =   "&Proteina :"
               Height          =   210
               Left            =   800
               TabIndex        =   29
               Top             =   1980
               Width           =   675
            End
            Begin VB.Label LblGordura 
               AutoSize        =   -1  'True
               Caption         =   "&Gordura :"
               Height          =   210
               Left            =   800
               TabIndex        =   33
               Top             =   2280
               Width           =   690
            End
            Begin VB.Label LblGordurasaturada 
               AutoSize        =   -1  'True
               Caption         =   "&Gordura Saturada :"
               Height          =   210
               Left            =   800
               TabIndex        =   37
               Top             =   2580
               Width           =   1395
            End
            Begin VB.Label LblColesterol 
               AutoSize        =   -1  'True
               Caption         =   "&Colesterol :"
               Height          =   210
               Left            =   5955
               TabIndex        =   48
               Top             =   1350
               Width           =   810
            End
            Begin VB.Label LblFibraalimentar 
               AutoSize        =   -1  'True
               Caption         =   "&Fibra Alimentar :"
               Height          =   210
               Left            =   5955
               TabIndex        =   52
               Top             =   1650
               Width           =   1170
            End
            Begin VB.Label LblCalcio 
               AutoSize        =   -1  'True
               Caption         =   "&Calcio :"
               Height          =   210
               Left            =   5955
               TabIndex        =   56
               Top             =   1950
               Width           =   525
            End
            Begin VB.Label LblFerro 
               AutoSize        =   -1  'True
               Caption         =   "&Ferro :"
               Height          =   210
               Left            =   5955
               TabIndex        =   60
               Top             =   2250
               Width           =   480
            End
            Begin VB.Label LblSodio 
               AutoSize        =   -1  'True
               Caption         =   "&Sódio :"
               Height          =   210
               Left            =   5955
               TabIndex        =   64
               Top             =   2550
               Width           =   495
            End
            Begin VB.Label LblBaseado 
               AutoSize        =   -1  'True
               Caption         =   "&Baseado :"
               Height          =   210
               Left            =   5955
               TabIndex        =   68
               Top             =   2850
               Width           =   735
            End
            Begin VB.Label LblPorcao 
               AutoSize        =   -1  'True
               Caption         =   "&Porção :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   800
               TabIndex        =   16
               Top             =   600
               Width           =   795
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "kcal"
               Height          =   210
               Left            =   3585
               TabIndex        =   23
               Top             =   1380
               Width           =   285
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "gramas"
               Height          =   210
               Left            =   3585
               TabIndex        =   27
               Top             =   1680
               Width           =   540
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "gramas"
               Height          =   210
               Left            =   3585
               TabIndex        =   31
               Top             =   1980
               Width           =   540
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "gramas"
               Height          =   210
               Left            =   3585
               TabIndex        =   35
               Top             =   2280
               Width           =   540
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "gramas"
               Height          =   210
               Left            =   3585
               TabIndex        =   39
               Top             =   2580
               Width           =   540
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "miligramas"
               Height          =   210
               Left            =   8415
               TabIndex        =   50
               Top             =   1350
               Width           =   750
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "miligramas"
               Height          =   210
               Left            =   8415
               TabIndex        =   58
               Top             =   1950
               Width           =   750
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "miligramas"
               Height          =   210
               Left            =   8415
               TabIndex        =   62
               Top             =   2250
               Width           =   750
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "miligramas"
               Height          =   210
               Left            =   8415
               TabIndex        =   66
               Top             =   2550
               Width           =   750
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "miligramas"
               Height          =   210
               Left            =   8415
               TabIndex        =   54
               Top             =   1650
               Width           =   750
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "calorias diárias"
               Height          =   210
               Left            =   8415
               TabIndex        =   70
               Top             =   2910
               Width           =   1095
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "gramas"
               Height          =   210
               Left            =   3585
               TabIndex        =   43
               Top             =   2880
               Width           =   540
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "&Gordura Trans :"
               Height          =   210
               Left            =   800
               TabIndex        =   41
               Top             =   2880
               Width           =   1155
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   88
         Top             =   5070
         Width           =   10575
         _Version        =   65536
         _ExtentX        =   18653
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   89
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "frmCadProdutoReceita.frx":035E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   540
         TabIndex        =   90
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "frmCadProdutoReceita.frx":0AB0
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   91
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
         TabIndex        =   92
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "frmCadProdutoReceita.frx":1202
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   93
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "frmCadProdutoReceita.frx":1954
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   94
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "frmCadProdutoReceita.frx":20A6
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   210
         Left            =   5535
         TabIndex        =   95
         Top             =   5220
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton OptProduto 
         Caption         =   "Produto"
         Height          =   195
         Left            =   7360
         TabIndex        =   96
         Top             =   5220
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
         Top             =   5610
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
         Left            =   0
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
               Picture         =   "frmCadProdutoReceita.frx":2640
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":295C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":2C78
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":2F94
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":3870
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":3B8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":3FE0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":4434
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmCadProdutoReceita.frx":4750
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10740
         TabIndex        =   98
         ToolTipText     =   "EFETIVAR"
         Top             =   5040
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "frmCadProdutoReceita.frx":4A6A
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
         Left            =   120
         TabIndex        =   99
         Top             =   4800
         Width           =   11190
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   97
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
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadProdutoReceita"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCadProdutoReceita As Recordset
Dim TblCadProdutoReceitaAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    FraToledo.Left = 540
    FraToledo.Top = 120
    FraToledo.Visible = False
    ListaToledo.Clear
    ListaToledo.AddItem ("   ##################################################")
    ListaToledo.AddItem ("   USE O SEGUINTE FORMATO 10g-3,1/2 [Colher Sopa]    ")
    ListaToledo.AddItem ("   ##################################################")
    ListaToledo.AddItem ("   Exemplo : 10 gramas ou 3 e meia Colheres de Sopa  ")
    ListaToledo.AddItem ("   --------------------------------------------------")
    ListaToledo.AddItem ("   Medidas Oficiais válidas em minusculo:g- ml- un-  ")
    ListaToledo.AddItem ("                    sempre com o hífem s/espaço.     ")
    ListaToledo.AddItem ("   --------------------------------------------------")
    ListaToledo.AddItem ("   Medidas Caseiras use após o hífem inteiro , fração")
    ListaToledo.AddItem ("                    sempre com a ( , ) sem espaço.   ")
    ListaToledo.AddItem ("   --------------------------------------------------")
    ListaToledo.AddItem ("   Medidas Caseiras válidas dentro do Conchete ...   ")
    ListaToledo.AddItem ("             [Colher Sopa] [Colher Café] [Colher Chá]")
    ListaToledo.AddItem ("             [Xícara] [De Xícara]  [Unidade] [Pacote]")
    ListaToledo.AddItem ("             [Fatia]  [Fatia Fina]  [Pedaço]  [Folha]")
    ListaToledo.AddItem ("             [Pão]  [Biscoito] [Bisnaguinha]  [Disco]")
    ListaToledo.AddItem ("             [Copo]   [Porção]   [Tablete]    [Sache]")
    ListaToledo.AddItem ("             [Almôndega]   [Bife]   [Filé]   [Concha]")
    ListaToledo.AddItem ("             [Bala]  [Prato Fundo]  [Pitada]   [Lata]")
    ListaToledo.AddItem ("   --------------------------------------------------")
    ListaToledo.AddItem ("   Unidades Caseiras válidas com a ( , ) virgula para")
    ListaToledo.AddItem ("   separar o inteiro obrigatório da fraçãol:,1/4 ,1/2")
    ListaToledo.AddItem ("   ,1/3 ,2/3 ,3/4 - Ex:  apenas 3/4 informe 0,3/4    ")
    ListaToledo.AddItem ("                         Apenas 2   informe 2,0      ")
    ListaToledo.AddItem ("   ##################################################")
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Receitas e Tabelas Nutricionais"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Receitas e Tabelas Nutricionais"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub CmdToledo_Click(Index As Integer)
    If Index = 0 Then FraToledo.Visible = True
    If Index = 1 Then FraToledo.Visible = False
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    CmdToledo(0).Visible = False
    CmdToledo(1).Visible = False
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
    OptCodigo.Visible = False
    OptProduto.Visible = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    CmdToledo(0).Visible = True
    CmdToledo(1).Visible = True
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
    TxtCodigo.Enabled = True
    TxtPadrao.Enabled = True
    TxtProduto.Enabled = True
    TxtTipo.Enabled = True
    TxtObservacao.Enabled = True
    For A = 1 To 15
        TxtLinha(A).Enabled = True
    Next A
    TxtNaoEnviar.Enabled = True
    TxtPorcao.Enabled = True
    TxtVrcalorico.Enabled = True
    TxtVdcalorico.Enabled = True
    TxtCarboidrato.Enabled = True
    TxtVdcarboidrato.Enabled = True
    TxtProteina.Enabled = True
    TxtVdproteina.Enabled = True
    TxtGordura.Enabled = True
    TxtVdgordura.Enabled = True
    TxtGordurasaturada.Enabled = True
    TxtVdgordurasaturada.Enabled = True
    TxtGorduraTrans.Enabled = True
    TxtVdgorduraTrans.Enabled = True
    TxtColesterol.Enabled = True
    TxtVdcolesterol.Enabled = True
    TxtFibraalimentar.Enabled = True
    TxtVdfibraalimentar.Enabled = True
    TxtCalcio.Enabled = True
    TxtVdcalcio.Enabled = True
    TxtFerro.Enabled = True
    TxtVdferro.Enabled = True
    TxtSodio.Enabled = True
    TxtVdsodio.Enabled = True
    TxtBaseado.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtPadrao.Enabled = False
    TxtProduto.Enabled = False
    TxtTipo.Enabled = False
    TxtObservacao.Enabled = False
    For A = 1 To 15
        TxtLinha(A).Enabled = False
    Next A
    TxtNaoEnviar.Enabled = False
    TxtPorcao.Enabled = False
    TxtVrcalorico.Enabled = False
    TxtVdcalorico.Enabled = False
    TxtCarboidrato.Enabled = False
    TxtVdcarboidrato.Enabled = False
    TxtProteina.Enabled = False
    TxtVdproteina.Enabled = False
    TxtGordura.Enabled = False
    TxtVdgordura.Enabled = False
    TxtGordurasaturada.Enabled = False
    TxtVdgordurasaturada.Enabled = False
    TxtGorduraTrans.Enabled = False
    TxtVdgorduraTrans.Enabled = False
    TxtColesterol.Enabled = False
    TxtVdcolesterol.Enabled = False
    TxtFibraalimentar.Enabled = False
    TxtVdfibraalimentar.Enabled = False
    TxtCalcio.Enabled = False
    TxtVdcalcio.Enabled = False
    TxtFerro.Enabled = False
    TxtVdferro.Enabled = False
    TxtSodio.Enabled = False
    TxtVdsodio.Enabled = False
    TxtBaseado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoReceita WHERE Codigo = " + AspTip + TblCadProdutoReceita("Codigo") + AspTip
    Set TblCadProdutoReceitaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoReceitaAux("Codigo"))) Then TxtCodigo = TblCadProdutoReceitaAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoReceitaAux("Produto"))) Then TxtProduto = TblCadProdutoReceitaAux("Produto") Else TxtProduto = ""
    If Not (IsNull(TblCadProdutoReceitaAux("Tipo"))) Then TxtTipo = TblCadProdutoReceitaAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblCadProdutoReceitaAux("Observacao"))) Then TxtObservacao = TblCadProdutoReceitaAux("Observacao") Else TxtObservacao = ""
    For A = 1 To 15
        If Not (IsNull(TblCadProdutoReceitaAux("Linha" + CStr(A)))) Then TxtLinha(A) = TblCadProdutoReceitaAux("Linha" + CStr(A)) Else TxtLinha(A) = ""
    Next A
    If Not (IsNull(TblCadProdutoReceitaAux("NaoEnviar"))) Then TxtNaoEnviar = TblCadProdutoReceitaAux("NaoEnviar") Else TxtNaoEnviar = ""
    If Not (IsNull(TblCadProdutoReceitaAux("Porcao"))) Then TxtPorcao = TblCadProdutoReceitaAux("Porcao") Else TxtPorcao = ""
    If Not (IsNull(TblCadProdutoReceitaAux("Vrcalorico"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vrcalorico"): Mascara: TxtVrcalorico = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdcalorico"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcalorico"): Mascara: TxtVdcalorico = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Carboidrato"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Carboidrato"): Mascara: TxtCarboidrato = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdcarboidrato"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcarboidrato"): Mascara: TxtVdcarboidrato = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Proteina"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Proteina"): Mascara: TxtProteina = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdproteina"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdproteina"): Mascara: TxtVdproteina = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Gordura"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Gordura"): Mascara: TxtGordura = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdgordura"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdgordura"): Mascara: TxtVdgordura = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Gordurasaturada"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Gordurasaturada"): Mascara: TxtGordurasaturada = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdgordurasaturada"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdgordurasaturada"): Mascara: TxtVdgordurasaturada = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("GorduraTrans"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("GorduraTrans"): Mascara: TxtGorduraTrans = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("VdgorduraTrans"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("VdgorduraTrans"): Mascara: TxtVdgorduraTrans = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Colesterol"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Colesterol"): Mascara: TxtColesterol = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdcolesterol"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcolesterol"): Mascara: TxtVdcolesterol = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Fibraalimentar"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Fibraalimentar"): Mascara: TxtFibraalimentar = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdfibraalimentar"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdfibraalimentar"): Mascara: TxtVdfibraalimentar = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Calcio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Calcio"): Mascara: TxtCalcio = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdcalcio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcalcio"): Mascara: TxtVdcalcio = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Ferro"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Ferro"): Mascara: TxtFerro = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdferro"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdferro"): Mascara: TxtVdferro = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Sodio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Sodio"): Mascara: TxtSodio = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Vdsodio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdsodio"): Mascara: TxtVdsodio = MascRet
    If Not (IsNull(TblCadProdutoReceitaAux("Baseado"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Baseado"): Mascara: TxtBaseado = MascRet
    SQL = " SELECT NomeReduzido FROM CadProduto Where Codigo = " + MSqlStr(TxtCodigo)
    Set TblProduto = AbreTabela.SqlSELECT(SQL)
    TxtProduto = TblProduto("NomeReduzido")
    Set TblProduto = Nothing
    Codigo = TxtCodigo
    DispLblNavegacao
    DispEtiqueta
End Sub
Private Sub DispLblNavegacao()
    If TxtProduto <> "" Then
        LblNavegacao = TxtCodigo + " " + TxtPadrao + " " + TxtProduto
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
    For A = 1 To 15
        NCpo = NCpo + 1: Cpo(NCpo) = "Linha" + CStr(A): CpoTxt(NCpo) = TxtLinha(A): CpoMas(NCpo) = "A55"
    Next A
    NCpo = NCpo + 1: Cpo(NCpo) = "NaoEnviar": CpoTxt(NCpo) = TxtNaoEnviar: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Porcao": CpoTxt(NCpo) = TxtPorcao: CpoMas(NCpo) = "A35"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vrcalorico": CpoTxt(NCpo) = TxtVrcalorico: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdcalorico": CpoTxt(NCpo) = TxtVdcalorico: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Carboidrato": CpoTxt(NCpo) = TxtCarboidrato: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdcarboidrato": CpoTxt(NCpo) = TxtVdcarboidrato: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Proteina": CpoTxt(NCpo) = TxtProteina: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdproteina": CpoTxt(NCpo) = TxtVdproteina: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Gordura": CpoTxt(NCpo) = TxtGordura: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdgordura": CpoTxt(NCpo) = TxtVdgordura: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Gordurasaturada": CpoTxt(NCpo) = TxtGordurasaturada: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdgordurasaturada": CpoTxt(NCpo) = TxtVdgordurasaturada: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "GorduraTrans": CpoTxt(NCpo) = TxtGorduraTrans: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "VdgorduraTrans": CpoTxt(NCpo) = TxtVdgorduraTrans: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Colesterol": CpoTxt(NCpo) = TxtColesterol: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdcolesterol": CpoTxt(NCpo) = TxtVdcolesterol: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fibraalimentar": CpoTxt(NCpo) = TxtFibraalimentar: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdfibraalimentar": CpoTxt(NCpo) = TxtVdfibraalimentar: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Calcio": CpoTxt(NCpo) = TxtCalcio: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdcalcio": CpoTxt(NCpo) = TxtVdcalcio: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ferro": CpoTxt(NCpo) = TxtFerro: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdferro": CpoTxt(NCpo) = TxtVdferro: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sodio": CpoTxt(NCpo) = TxtSodio: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vdsodio": CpoTxt(NCpo) = TxtVdsodio: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Baseado": CpoTxt(NCpo) = TxtBaseado: CpoMas(NCpo) = "9999#.#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "A22"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A50"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadProdutoReceita WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = " SELECT Max(Codigo) FROM CadProdutoReceita"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadProdutoReceita WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "#####-#": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadProdutoReceita(" + Chr(13)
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
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadProdutoReceita SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TabNavegacao.Tab = 0
    TxtCodigo = ""
    TxtPadrao = ""
    TxtProduto = ""
    TxtTipo = ""
    TxtObservacao = ""
    For A = 1 To 15
        TxtLinha(A) = ""
    Next A
    TxtNaoEnviar = ""
    TxtPorcao = ""
    TxtVrcalorico = ""
    TxtVdcalorico = ""
    TxtCarboidrato = ""
    TxtVdcarboidrato = ""
    TxtProteina = ""
    TxtVdproteina = ""
    TxtGordura = ""
    TxtVdgordura = ""
    TxtGordurasaturada = ""
    TxtVdgordurasaturada = ""
    TxtGorduraTrans = ""
    TxtVdgorduraTrans = ""
    TxtColesterol = ""
    TxtVdcolesterol = ""
    TxtFibraalimentar = ""
    TxtVdfibraalimentar = ""
    TxtCalcio = ""
    TxtVdcalcio = ""
    TxtFerro = ""
    TxtVdferro = ""
    TxtSodio = ""
    TxtVdsodio = ""
    TxtBaseado = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtPadrao = "" Then TxtPadrao.SetFocus: Exit Sub
    If TxtProduto = "" Then TxtProduto.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    If TxtLinha(1) = "" Then TxtLinha(1).SetFocus: Exit Sub
    'If TxtNaoEnviar = "" Then TxtNaoEnviar.SetFocus: Exit Sub
    If TxtPorcao = "" Then GoTo 1000
    If TxtVrcalorico = "" Then TxtVrcalorico.SetFocus: Exit Sub
    If TxtVdcalorico = "" Then TxtVdcalorico.SetFocus: Exit Sub
    If TxtCarboidrato = "" Then TxtCarboidrato.SetFocus: Exit Sub
    If TxtVdcarboidrato = "" Then TxtVdcarboidrato.SetFocus: Exit Sub
    If TxtProteina = "" Then TxtProteina.SetFocus: Exit Sub
    If TxtVdproteina = "" Then TxtVdproteina.SetFocus: Exit Sub
    If TxtGordura = "" Then TxtGordura.SetFocus: Exit Sub
    If TxtVdgordura = "" Then TxtVdgordura.SetFocus: Exit Sub
    If TxtGordurasaturada = "" Then TxtGordurasaturada.SetFocus: Exit Sub
    If TxtVdgordurasaturada = "" Then TxtVdgordurasaturada.SetFocus: Exit Sub
    If TxtGorduraTrans = "" Then TxtGorduraTrans.SetFocus: Exit Sub
    If TxtVdgorduraTrans = "" Then TxtVdgorduraTrans.SetFocus: Exit Sub
    If TxtColesterol = "" Then TxtColesterol.SetFocus: Exit Sub
    If TxtVdcolesterol = "" Then TxtVdcolesterol.SetFocus: Exit Sub
    If TxtFibraalimentar = "" Then TxtFibraalimentar.SetFocus: Exit Sub
    If TxtVdfibraalimentar = "" Then TxtVdfibraalimentar.SetFocus: Exit Sub
    If TxtCalcio = "" Then TxtCalcio.SetFocus: Exit Sub
    If TxtVdcalcio = "" Then TxtVdcalcio.SetFocus: Exit Sub
    If TxtFerro = "" Then TxtFerro.SetFocus: Exit Sub
    If TxtVdferro = "" Then TxtVdferro.SetFocus: Exit Sub
    If TxtSodio = "" Then TxtSodio.SetFocus: Exit Sub
    If TxtVdsodio = "" Then TxtVdsodio.SetFocus: Exit Sub
    If TxtBaseado = "" Then TxtBaseado.SetFocus: Exit Sub
1000
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TxtCodigo = "" Then Exit Sub
    If TabNavegacao.Tab = 1 Then
        FraToledo.Visible = False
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
        OptProduto.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Codigo FROM CadProdutoReceita ORDER BY Codigo"
        Set TblCadProdutoReceita = AbreTabela.SqlSELECT(SQL)
        TblCadProdutoReceita.MoveFirst
        Screen.MousePointer = 0
        SQL = " SELECT Count(*) FROM CadProdutoReceita"
        Navega.Max = PSqlCount(SQL)
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoReceita.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoReceita"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProdutoReceita.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadProdutoReceita Where Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadProdutoReceita = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadProdutoReceita.EOF) Then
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
    End If
    OptCodigo_Click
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
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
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
    TblCadProdutoReceita.MoveFirst
    Ler_Tabela
    Navega.Value = 0
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    On Error Resume Next
    If TblCadProdutoReceita.BOF Then Exit Sub
    TblCadProdutoReceita.MovePrevious
    If TblCadProdutoReceita.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    On Error Resume Next
    If TblCadProdutoReceita.EOF Then Exit Sub
    TblCadProdutoReceita.MoveNext
    If TblCadProdutoReceita.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblCadProdutoReceita.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    On Error Resume Next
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
    On Error Resume Next
    NavegaPosicao
End Sub
Private Sub Navega_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Navega_Scroll()
    On Error Resume Next
    TblCadProdutoReceita.MoveFirst
    TblCadProdutoReceita.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadProdutoReceita ORDER BY Codigo"
    Set TblCadProdutoReceita = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoReceita.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptProduto_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadProdutoReceita ORDER BY Produto"
    Set TblCadProdutoReceita = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoReceita.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F9]-Grid  [F2]-Produto"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProdutoReceita.Show
    End If
    If KeyCode = vbKeyF2 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProduto.Show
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
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    MascTip = "#####-#": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    MCalcDac
    SQL = " SELECT Codigo, NomeReduzido FROM CadProduto Where Codigo = " + MSqlStr(TxtCodigo)
    Set TblProduto = AbreTabela.SqlSELECT(SQL)
    If TblProduto.EOF Then
        MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
        Limpa_Campos
        TxtCodigo.SetFocus
        Exit Sub
    Else
        TxtProduto = TblProduto("NomeReduzido")
        Set TblProduto = Nothing
        DispLblNavegacao
    End If
    SQL = " SELECT Codigo FROM CadProdutoReceita Where Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadProdutoReceita = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProdutoReceita.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Receita Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtPadrao = ""
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
    DispLblNavegacao
End Sub
Private Sub TxtPadrao_GotFocus()
    MensStatusBar "[F9]-Grid  [F2]-Produto"
    If TxtPadrao = "" Then TxtPadrao = TxtCodigo
    TxtPadrao.SelStart = 0
    TxtPadrao.SelLength = Len(TxtPadrao)
    TxtPadrao.BackColor = &H80000016
End Sub
Private Sub TxtPadrao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPadrao = ""
        FocoPoint = True
        Set Foco = FrmCadProdutoReceita.TxtPadrao
        FrmGridCadProdutoReceita.Show
    End If
    If KeyCode = vbKeyF2 Then
        TxtPadrao = ""
        FocoPoint = True
        Set Foco = FrmCadProdutoReceita.TxtPadrao
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPadrao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPadrao_LostFocus()
    TxtPadrao.BackColor = &H80000005
    If Len(TxtPadrao) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtPadrao: Mascara: TxtPadrao = MascRet
        MCalcDacPadrao
        If TxtCodigo <> TxtPadrao Then
            SQL = " SELECT Codigo FROM CadProdutoReceita Where Codigo = " + AspTip + TxtPadrao + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Receita não Cadastrada", vbExclamation, "Atenção !!!"
                TxtPadrao.SetFocus
                Exit Sub
            End If
            Set TblCons = Nothing
        End If
        SQL = " SELECT Codigo FROM CadProduto Where Codigo = " + AspTip + TxtPadrao + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtPadrao.SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
        If TxtCodigo <> TxtPadrao Then
            Msg = MsgBox("Deseja duplicar dados da Receita " + TxtPadrao + " para esta ???", vbQuestion + vbYesNo, "Atenção !!!")
            If Msg = vbYes Then
                SQL = " SELECT * FROM CadProdutoReceita WHERE Codigo = " + AspTip + TxtPadrao + AspTip
                Set TblCadProdutoReceitaAux = AbreTabela.SqlSELECT(SQL)
                If Not (IsNull(TblCadProdutoReceitaAux("Tipo"))) Then TxtTipo = TblCadProdutoReceitaAux("Tipo") Else TxtTipo = ""
                If Not (IsNull(TblCadProdutoReceitaAux("Observacao"))) Then TxtObservacao = TblCadProdutoReceitaAux("Observacao") Else TxtObservacao = ""
                For A = 1 To 15
                    If Not (IsNull(TblCadProdutoReceitaAux("Linha" + CStr(A)))) Then TxtLinha(A) = TblCadProdutoReceitaAux("Linha" + CStr(A)) Else TxtLinha(A) = ""
                Next A
                If Not (IsNull(TblCadProdutoReceitaAux("NaoEnviar"))) Then TxtNaoEnviar = TblCadProdutoReceitaAux("NaoEnviar") Else TxtNaoEnviar = ""
                If Not (IsNull(TblCadProdutoReceitaAux("Porcao"))) Then TxtPorcao = TblCadProdutoReceitaAux("Porcao") Else TxtPorcao = ""
                If Not (IsNull(TblCadProdutoReceitaAux("Vrcalorico"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vrcalorico"): Mascara: TxtVrcalorico = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdcalorico"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcalorico"): Mascara: TxtVdcalorico = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Carboidrato"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Carboidrato"): Mascara: TxtCarboidrato = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdcarboidrato"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcarboidrato"): Mascara: TxtVdcarboidrato = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Proteina"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Proteina"): Mascara: TxtProteina = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdproteina"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdproteina"): Mascara: TxtVdproteina = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Gordura"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Gordura"): Mascara: TxtGordura = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdgordura"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdgordura"): Mascara: TxtVdgordura = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Gordurasaturada"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Gordurasaturada"): Mascara: TxtGordurasaturada = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdgordurasaturada"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdgordurasaturada"): Mascara: TxtVdgordurasaturada = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("GorduraTrans"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("GorduraTrans"): Mascara: TxtGorduraTrans = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("VdgorduraTrans"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("VdgorduraTrans"): Mascara: TxtVdgorduraTrans = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Colesterol"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Colesterol"): Mascara: TxtColesterol = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdcolesterol"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcolesterol"): Mascara: TxtVdcolesterol = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Fibraalimentar"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Fibraalimentar"): Mascara: TxtFibraalimentar = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdfibraalimentar"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdfibraalimentar"): Mascara: TxtVdfibraalimentar = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Calcio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Calcio"): Mascara: TxtCalcio = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdcalcio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdcalcio"): Mascara: TxtVdcalcio = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Ferro"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Ferro"): Mascara: TxtFerro = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdferro"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdferro"): Mascara: TxtVdferro = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Sodio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Sodio"): Mascara: TxtSodio = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Vdsodio"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Vdsodio"): Mascara: TxtVdsodio = MascRet
                If Not (IsNull(TblCadProdutoReceitaAux("Baseado"))) Then MascTip = "9999#,#": MascCpo = TblCadProdutoReceitaAux("Baseado"): Mascara: TxtBaseado = MascRet
                Set TblCadProdutoReceitaAux = Nothing
            End If
        End If
    End If
    DispLblNavegacao
End Sub
Private Sub TxtProduto_GotFocus()
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    DispLblNavegacao
End Sub
Private Sub TxtTipo_GotFocus()
    If TxtTipo = "" And Opcao = "I" Then TxtTipo = "P"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    If TxtTipo <> "" Then
        If Not (TxtTipo = "P" Or TxtTipo = "U") Then
            MsgBox "[P] para Peso" + Chr(13) + Chr(13) + "[U] para Unidade", vbExclamation, "Atenção !!!"
            TxtTipo.SetFocus
        End If
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 1: TxtPorcao.SetFocus: Exit Sub
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 1: TxtPorcao.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtLinha_GotFocus(Index As Integer)
    TxtLinha(Index).SelStart = 0
    TxtLinha(Index).SelLength = Len(TxtLinha(Index))
    TxtLinha(Index).BackColor = &H80000016
End Sub
Private Sub TxtLinha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then
       If Index = 1 Then
          TabNavegacao.Tab = 1: TxtBaseado.SetFocus
       Else
          SendKeys "+{TAB}"
       End If
    End If
    If KeyCode = vbKeyDown Then
       If Index = 15 Then
          CmdOkEfetivar.SetFocus
       Else
          SendKeys "{TAB}"
       End If
    End If
End Sub
Private Sub TxtLinha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 15 Then
           CmdOkEfetivar.SetFocus
       Else
           SendKeys "{TAB}"
       End If
       Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLinha_LostFocus(Index As Integer)
    If Index >= 1 And Index <= 5 Then TxtLinha(Index).BackColor = &H80000005
    If Index >= 6 And Index <= 10 Then TxtLinha(Index).BackColor = &HC0FFFF
    If Index >= 11 And Index <= 15 Then TxtLinha(Index).BackColor = &HC0FFC0
    DispEtiqueta
End Sub
Private Sub DispEtiqueta()
    LblPeq.Caption = ""
    LblMed.Caption = ""
    LblGra.Caption = ""
    For A = 1 To 15
       If A <= 5 Then LblPeq.Caption = LblPeq.Caption + TxtLinha(A) + Chr(13)
       If A <= 10 Then LblMed.Caption = LblMed.Caption + TxtLinha(A) + Chr(13)
       If A <= 15 Then LblGra.Caption = LblGra.Caption + TxtLinha(A) + Chr(13)
    Next A
End Sub
Private Sub TxtNaoEnviar_DblClick()
    If Trim(TxtNaoEnviar) = "" Then TxtNaoEnviar = "X": Exit Sub
    If TxtNaoEnviar = "X" Then TxtNaoEnviar = "": Exit Sub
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
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPorcao_GotFocus()
    TxtPorcao.SelStart = 0
    TxtPorcao.SelLength = Len(TxtPorcao)
    TxtPorcao.BackColor = &H80000016
End Sub
Private Sub TxtPorcao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 0: TxtObservacao.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPorcao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPorcao_LostFocus()
    TxtPorcao.BackColor = &H80000005
    If TxtPorcao = "" Then
        TxtVrcalorico = ""
        TxtVdcalorico = ""
        TxtCarboidrato = ""
        TxtVdcarboidrato = ""
        TxtProteina = ""
        TxtVdproteina = ""
        TxtGordura = ""
        TxtVdgordura = ""
        TxtGordurasaturada = ""
        TxtVdgordurasaturada = ""
        TxtGorduraTrans = ""
        TxtVdgorduraTrans = ""
        TxtColesterol = ""
        TxtVdcolesterol = ""
        TxtFibraalimentar = ""
        TxtVdfibraalimentar = ""
        TxtCalcio = ""
        TxtVdcalcio = ""
        TxtFerro = ""
        TxtVdferro = ""
        TxtSodio = ""
        TxtVdsodio = ""
        TxtBaseado = ""
    End If
End Sub
Private Sub TxtVrcalorico_GotFocus()
    TxtVrcalorico.SelStart = 0
    TxtVrcalorico.SelLength = Len(TxtVrcalorico)
    TxtVrcalorico.BackColor = &H80000016
End Sub
Private Sub TxtVrcalorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVrcalorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVrcalorico_LostFocus()
    TxtVrcalorico.BackColor = &H80000005
    If Len(TxtVrcalorico) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVrcalorico: Mascara: TxtVrcalorico = MascRet
    End If
End Sub
Private Sub TxtVdcalorico_GotFocus()
    TxtVdcalorico.SelStart = 0
    TxtVdcalorico.SelLength = Len(TxtVdcalorico)
    TxtVdcalorico.BackColor = &H80000016
End Sub
Private Sub TxtVdcalorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdcalorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdcalorico_LostFocus()
    TxtVdcalorico.BackColor = &H80000005
    If Len(TxtVdcalorico) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdcalorico: Mascara: TxtVdcalorico = MascRet
    End If
End Sub
Private Sub TxtCarboidrato_GotFocus()
    TxtCarboidrato.SelStart = 0
    TxtCarboidrato.SelLength = Len(TxtCarboidrato)
    TxtCarboidrato.BackColor = &H80000016
End Sub
Private Sub TxtCarboidrato_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCarboidrato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCarboidrato_LostFocus()
    TxtCarboidrato.BackColor = &H80000005
    If Len(TxtCarboidrato) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtCarboidrato: Mascara: TxtCarboidrato = MascRet
    End If
End Sub
Private Sub TxtVdcarboidrato_GotFocus()
    TxtVdcarboidrato.SelStart = 0
    TxtVdcarboidrato.SelLength = Len(TxtVdcarboidrato)
    TxtVdcarboidrato.BackColor = &H80000016
End Sub
Private Sub TxtVdcarboidrato_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdcarboidrato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdcarboidrato_LostFocus()
    TxtVdcarboidrato.BackColor = &H80000005
    If Len(TxtVdcarboidrato) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdcarboidrato: Mascara: TxtVdcarboidrato = MascRet
    End If
End Sub
Private Sub TxtProteina_GotFocus()
    TxtProteina.SelStart = 0
    TxtProteina.SelLength = Len(TxtProteina)
    TxtProteina.BackColor = &H80000016
End Sub
Private Sub TxtProteina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProteina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProteina_LostFocus()
    TxtProteina.BackColor = &H80000005
    If Len(TxtProteina) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtProteina: Mascara: TxtProteina = MascRet
    End If
End Sub
Private Sub TxtVdproteina_GotFocus()
    TxtVdproteina.SelStart = 0
    TxtVdproteina.SelLength = Len(TxtVdproteina)
    TxtVdproteina.BackColor = &H80000016
End Sub
Private Sub TxtVdproteina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdproteina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdproteina_LostFocus()
    TxtVdproteina.BackColor = &H80000005
    If Len(TxtVdproteina) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdproteina: Mascara: TxtVdproteina = MascRet
    End If
End Sub
Private Sub TxtGordura_GotFocus()
    TxtGordura.SelStart = 0
    TxtGordura.SelLength = Len(TxtGordura)
    TxtGordura.BackColor = &H80000016
End Sub
Private Sub TxtGordura_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGordura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGordura_LostFocus()
    TxtGordura.BackColor = &H80000005
    If Len(TxtGordura) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtGordura: Mascara: TxtGordura = MascRet
    End If
End Sub
Private Sub TxtVdgordura_GotFocus()
    TxtVdgordura.SelStart = 0
    TxtVdgordura.SelLength = Len(TxtVdgordura)
    TxtVdgordura.BackColor = &H80000016
End Sub
Private Sub TxtVdgordura_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdgordura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdgordura_LostFocus()
    TxtVdgordura.BackColor = &H80000005
    If Len(TxtVdgordura) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdgordura: Mascara: TxtVdgordura = MascRet
    End If
End Sub
Private Sub TxtGordurasaturada_GotFocus()
    TxtGordurasaturada.SelStart = 0
    TxtGordurasaturada.SelLength = Len(TxtGordurasaturada)
    TxtGordurasaturada.BackColor = &H80000016
End Sub
Private Sub TxtGordurasaturada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGordurasaturada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGordurasaturada_LostFocus()
    TxtGordurasaturada.BackColor = &H80000005
    If Len(TxtGordurasaturada) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtGordurasaturada: Mascara: TxtGordurasaturada = MascRet
    End If
End Sub
Private Sub TxtVdgordurasaturada_GotFocus()
    TxtVdgordurasaturada.SelStart = 0
    TxtVdgordurasaturada.SelLength = Len(TxtVdgordurasaturada)
    TxtVdgordurasaturada.BackColor = &H80000016
End Sub
Private Sub TxtVdgordurasaturada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdgordurasaturada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdgordurasaturada_LostFocus()
    TxtVdgordurasaturada.BackColor = &H80000005
    If Len(TxtVdgordurasaturada) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdgordurasaturada: Mascara: TxtVdgordurasaturada = MascRet
    End If
End Sub
Private Sub TxtGorduraTrans_GotFocus()
    TxtGorduraTrans.SelStart = 0
    TxtGorduraTrans.SelLength = Len(TxtGorduraTrans)
    TxtGorduraTrans.BackColor = &H80000016
End Sub
Private Sub TxtGorduraTrans_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGorduraTrans_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGorduraTrans_LostFocus()
    TxtGorduraTrans.BackColor = &H80000005
    If Len(TxtGorduraTrans) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtGorduraTrans: Mascara: TxtGorduraTrans = MascRet
    End If
End Sub
Private Sub TxtVdgorduraTrans_GotFocus()
    TxtVdgorduraTrans.SelStart = 0
    TxtVdgorduraTrans.SelLength = Len(TxtVdgorduraTrans)
    TxtVdgorduraTrans.BackColor = &H80000016
End Sub
Private Sub TxtVdgorduraTrans_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdgorduraTrans_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdgorduraTrans_LostFocus()
    TxtVdgorduraTrans.BackColor = &H80000005
    If Len(TxtVdgorduraTrans) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdgorduraTrans: Mascara: TxtVdgorduraTrans = MascRet
    End If
End Sub
Private Sub TxtColesterol_GotFocus()
    TxtColesterol.SelStart = 0
    TxtColesterol.SelLength = Len(TxtColesterol)
    TxtColesterol.BackColor = &H80000016
End Sub
Private Sub TxtColesterol_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtColesterol_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtColesterol_LostFocus()
    TxtColesterol.BackColor = &H80000005
    If Len(TxtColesterol) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtColesterol: Mascara: TxtColesterol = MascRet
    End If
End Sub
Private Sub TxtVdcolesterol_GotFocus()
    TxtVdcolesterol.SelStart = 0
    TxtVdcolesterol.SelLength = Len(TxtVdcolesterol)
    TxtVdcolesterol.BackColor = &H80000016
End Sub
Private Sub TxtVdcolesterol_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdcolesterol_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdcolesterol_LostFocus()
    TxtVdcolesterol.BackColor = &H80000005
    If Len(TxtVdcolesterol) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdcolesterol: Mascara: TxtVdcolesterol = MascRet
    End If
End Sub
Private Sub TxtFibraalimentar_GotFocus()
    TxtFibraalimentar.SelStart = 0
    TxtFibraalimentar.SelLength = Len(TxtFibraalimentar)
    TxtFibraalimentar.BackColor = &H80000016
End Sub
Private Sub TxtFibraalimentar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFibraalimentar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFibraalimentar_LostFocus()
    TxtFibraalimentar.BackColor = &H80000005
    If Len(TxtFibraalimentar) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtFibraalimentar: Mascara: TxtFibraalimentar = MascRet
    End If
End Sub
Private Sub TxtVdfibraalimentar_GotFocus()
    TxtVdfibraalimentar.SelStart = 0
    TxtVdfibraalimentar.SelLength = Len(TxtVdfibraalimentar)
    TxtVdfibraalimentar.BackColor = &H80000016
End Sub
Private Sub TxtVdfibraalimentar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdfibraalimentar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdfibraalimentar_LostFocus()
    TxtVdfibraalimentar.BackColor = &H80000005
    If Len(TxtVdfibraalimentar) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdfibraalimentar: Mascara: TxtVdfibraalimentar = MascRet
    End If
End Sub
Private Sub TxtCalcio_GotFocus()
    TxtCalcio.SelStart = 0
    TxtCalcio.SelLength = Len(TxtCalcio)
    TxtCalcio.BackColor = &H80000016
End Sub
Private Sub TxtCalcio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCalcio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCalcio_LostFocus()
    TxtCalcio.BackColor = &H80000005
    If Len(TxtCalcio) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtCalcio: Mascara: TxtCalcio = MascRet
    End If
End Sub
Private Sub TxtVdcalcio_GotFocus()
    TxtVdcalcio.SelStart = 0
    TxtVdcalcio.SelLength = Len(TxtVdcalcio)
    TxtVdcalcio.BackColor = &H80000016
End Sub
Private Sub TxtVdcalcio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdcalcio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdcalcio_LostFocus()
    TxtVdcalcio.BackColor = &H80000005
    If Len(TxtVdcalcio) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdcalcio: Mascara: TxtVdcalcio = MascRet
    End If
End Sub
Private Sub TxtFerro_GotFocus()
    TxtFerro.SelStart = 0
    TxtFerro.SelLength = Len(TxtFerro)
    TxtFerro.BackColor = &H80000016
End Sub
Private Sub TxtFerro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFerro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFerro_LostFocus()
    TxtFerro.BackColor = &H80000005
    If Len(TxtFerro) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtFerro: Mascara: TxtFerro = MascRet
    End If
End Sub
Private Sub TxtVdferro_GotFocus()
    TxtVdferro.SelStart = 0
    TxtVdferro.SelLength = Len(TxtVdferro)
    TxtVdferro.BackColor = &H80000016
End Sub
Private Sub TxtVdferro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdferro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdferro_LostFocus()
    TxtVdferro.BackColor = &H80000005
    If Len(TxtVdferro) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdferro: Mascara: TxtVdferro = MascRet
    End If
End Sub
Private Sub TxtSodio_GotFocus()
    TxtSodio.SelStart = 0
    TxtSodio.SelLength = Len(TxtSodio)
    TxtSodio.BackColor = &H80000016
End Sub
Private Sub TxtSodio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSodio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSodio_LostFocus()
    TxtSodio.BackColor = &H80000005
    If Len(TxtSodio) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtSodio: Mascara: TxtSodio = MascRet
    End If
End Sub
Private Sub TxtVdsodio_GotFocus()
    TxtVdsodio.SelStart = 0
    TxtVdsodio.SelLength = Len(TxtVdsodio)
    TxtVdsodio.BackColor = &H80000016
End Sub
Private Sub TxtVdsodio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVdsodio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVdsodio_LostFocus()
    TxtVdsodio.BackColor = &H80000005
    If Len(TxtVdsodio) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtVdsodio: Mascara: TxtVdsodio = MascRet
    End If
End Sub
Private Sub TxtBaseado_GotFocus()
    If Opcao = "I" Then
        TxtBaseado = "2500"
    End If
    TxtBaseado.SelStart = 0
    TxtBaseado.SelLength = Len(TxtBaseado)
    TxtBaseado.BackColor = &H80000016
End Sub
Private Sub TxtBaseado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then If KeyCode = vbKeyDown Then TabNavegacao.Tab = 2: TxtLinha(1).SetFocus: Exit Sub
End Sub
Private Sub TxtBaseado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 2: TxtLinha(1).SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseado_LostFocus()
    TxtBaseado.BackColor = &H80000005
    If Len(TxtBaseado) <> 0 Then
        MascTip = "9999#,#": MascCpo = TxtBaseado: Mascara: TxtBaseado = MascRet
    End If
End Sub
Private Sub MCalcDac()
    Calcular = 0: WZA = Left$(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid$(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtCodigo = Left$(TxtCodigo, 5) + "-" + Right$(Str$(Calcular), 1)
End Sub
Private Sub MCalcDacPadrao()
    Calcular = 0: WZA = Left$(TxtPadrao, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid$(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtPadrao = Left$(TxtPadrao, 5) + "-" + Right$(Str$(Calcular), 1)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
