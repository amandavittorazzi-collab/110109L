VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContPlano 
   Caption         =   "Cadastro de Plano de Contas"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   240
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
   Icon            =   "FrmContPlano.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   5925
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.CommandButton CmdCsv 
         Caption         =   "F:\Sped.Csv"
         Height          =   210
         Left            =   10020
         TabIndex        =   89
         ToolTipText     =   "Buscar F:\Sped.Csv"
         Top             =   5670
         Width           =   1200
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4185
         Left            =   120
         TabIndex        =   71
         Top             =   210
         Width           =   11025
         _ExtentX        =   19447
         _ExtentY        =   7382
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmContPlano.frx":08CA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblRedutor"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "LblClassificacao"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "LblDescricao"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblElementar"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblNivel"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "LblUMmovimento"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label10"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Label14"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label15"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label11"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Label13"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Label18"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Label19"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Label12"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "Label16"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "LblCtaDinamicaPJDescricao"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "LblCtaDinamicaPrCsllDescricao"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "Label7"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "LblCtaDinamicaPrCsDescricao"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "Label5"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "Label20"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "LblCtaDinamicaPrIrDescricao"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "LblCtaDinamicaPresDescricao"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "Label1"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "Label21"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "LblCtaDinamicaIRDescricao"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "LblCtaDinamicaDescricao"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "CmdClassificacao"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "TxtRedutor"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "TxtDescricao"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "TxtElementar"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "TxtNivel"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "TxtUMovimento"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "SSFrame1"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "TxtCnpjCpf"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "TxtConta"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "TxtPadrao"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "TxtClassificacao"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "TxtLalur"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "TxtLalurB"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "TxtLacs"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "TxtLacsB"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).Control(42)=   "FraClassificacao"
         Tab(0).Control(42).Enabled=   0   'False
         Tab(0).Control(43)=   "TxtCtaDinamica"
         Tab(0).Control(43).Enabled=   0   'False
         Tab(0).Control(44)=   "TxtCtaDinamicaPrCsll"
         Tab(0).Control(44).Enabled=   0   'False
         Tab(0).Control(45)=   "TxtCtaDinamicaPrCs"
         Tab(0).Control(45).Enabled=   0   'False
         Tab(0).Control(46)=   "TxtCtaDinamicaPrIr"
         Tab(0).Control(46).Enabled=   0   'False
         Tab(0).Control(47)=   "TxtCtaDinamicaPres"
         Tab(0).Control(47).Enabled=   0   'False
         Tab(0).Control(48)=   "TxtCtaDinamicaPJ"
         Tab(0).Control(48).Enabled=   0   'False
         Tab(0).Control(49)=   "TxtCtaDinamicaIR"
         Tab(0).Control(49).Enabled=   0   'False
         Tab(0).ControlCount=   50
         TabCaption(1)   =   "Saldos"
         TabPicture(1)   =   "FrmContPlano.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "CmdImprimirSaldo"
         Tab(1).Control(1)=   "DBGridSaldo"
         Tab(1).Control(2)=   "CmdSaldoLast"
         Tab(1).Control(3)=   "CmdSaldoNext"
         Tab(1).Control(4)=   "CmdSaldoPrevious"
         Tab(1).Control(5)=   "CmdSaldoFirst"
         Tab(1).ControlCount=   6
         TabCaption(2)   =   "Saldos Centro de Custo"
         TabPicture(2)   =   "FrmContPlano.frx":0902
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "CmdImprimirSaldoCC"
         Tab(2).Control(1)=   "DBGridSaldoCC"
         Tab(2).Control(2)=   "CmdSaldoCCFirst"
         Tab(2).Control(3)=   "CmdSaldoCCPrevious"
         Tab(2).Control(4)=   "CmdSaldoCCNext"
         Tab(2).Control(5)=   "CmdSaldoCCLast"
         Tab(2).ControlCount=   6
         Begin VB.TextBox TxtCtaDinamicaIR 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   16
            TabIndex        =   36
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   2023
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamicaPJ 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   6
            TabIndex        =   39
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   2366
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamicaPres 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   6
            TabIndex        =   42
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   2709
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamicaPrIr 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   6
            TabIndex        =   45
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   3053
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamicaPrCs 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   6
            TabIndex        =   48
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   3398
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamicaPrCsll 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   6
            TabIndex        =   51
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   3743
            Width           =   880
         End
         Begin VB.TextBox TxtCtaDinamica 
            Alignment       =   2  'Center
            Height          =   340
            Left            =   2535
            MaxLength       =   2
            TabIndex        =   34
            ToolTipText     =   "Deixe em Branco para não definido"
            Top             =   1680
            Width           =   480
         End
         Begin VB.Frame FraClassificacao 
            Height          =   2595
            Left            =   10620
            TabIndex        =   13
            Top             =   3660
            Width           =   6495
            Begin Threed.SSCommand CmdSobe 
               Height          =   285
               Left            =   150
               TabIndex        =   15
               ToolTipText     =   "Sobe um Nével"
               Top             =   960
               Width           =   285
               _Version        =   65536
               _ExtentX        =   503
               _ExtentY        =   503
               _StockProps     =   78
               Caption         =   "+"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   0
            End
            Begin VB.ListBox ListaClassificacao 
               Height          =   2160
               Left            =   510
               TabIndex        =   14
               Top             =   270
               Width           =   5865
            End
            Begin Threed.SSCommand CmdDesce 
               Height          =   285
               Left            =   150
               TabIndex        =   16
               ToolTipText     =   "Desce um Nível"
               Top             =   1260
               Width           =   285
               _Version        =   65536
               _ExtentX        =   503
               _ExtentY        =   503
               _StockProps     =   78
               Caption         =   "-"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   0
            End
            Begin Threed.SSCommand CmdOk 
               Height          =   285
               Left            =   150
               TabIndex        =   17
               ToolTipText     =   "Desce um Nível"
               Top             =   1650
               Width           =   285
               _Version        =   65536
               _ExtentX        =   503
               _ExtentY        =   503
               _StockProps     =   78
               Caption         =   "OK"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   0
            End
            Begin VB.Label LblDispNivel 
               AutoSize        =   -1  'True
               Caption         =   "1"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Left            =   240
               TabIndex        =   18
               Top             =   2130
               Width           =   105
            End
         End
         Begin VB.TextBox TxtLacsB 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7530
            MaxLength       =   1
            TabIndex        =   32
            ToolTipText     =   "Marcar para aparecer no Demonstrativo B"
            Top             =   1370
            Width           =   250
         End
         Begin VB.TextBox TxtLacs 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6990
            MaxLength       =   1
            TabIndex        =   30
            ToolTipText     =   "(A)dição  (E)xclusão   (P)Compensação de Prejuízo   (L)ucro"
            Top             =   1370
            Width           =   250
         End
         Begin VB.TextBox TxtLalurB 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5880
            MaxLength       =   1
            TabIndex        =   28
            ToolTipText     =   "Marcar para aparecer no Demonstrativo B"
            Top             =   1370
            Width           =   250
         End
         Begin VB.TextBox TxtLalur 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   5460
            MaxLength       =   1
            TabIndex        =   26
            ToolTipText     =   "(A)dição  (E)xclusão   (P)Compensação de Prejuízo   (L)ucro"
            Top             =   1370
            Width           =   250
         End
         Begin VB.ComboBox TxtClassificacao 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   5505
            TabIndex        =   12
            Top             =   690
            Width           =   2000
         End
         Begin VB.ComboBox TxtPadrao 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7200
            TabIndex        =   6
            Top             =   350
            Width           =   585
         End
         Begin VB.ComboBox TxtConta 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   4050
            TabIndex        =   4
            Top             =   350
            Width           =   585
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3210
            MaxLength       =   14
            TabIndex        =   24
            Top             =   1370
            Width           =   1470
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   3645
            Left            =   8100
            TabIndex        =   53
            Top             =   390
            Width           =   2745
            _Version        =   65536
            _ExtentX        =   4842
            _ExtentY        =   6429
            _StockProps     =   14
            Caption         =   "&CLASSIFICAÇÕES"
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
            Font3D          =   2
            Begin VB.TextBox TxtIndSit 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2340
               MaxLength       =   1
               TabIndex        =   87
               ToolTipText     =   $"FrmContPlano.frx":091E
               Top             =   3300
               Width           =   250
            End
            Begin VB.TextBox TxtSpedEcf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   90
               MaxLength       =   20
               TabIndex        =   58
               Top             =   1320
               Width           =   2500
            End
            Begin VB.TextBox TxtContabilidade 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   120
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   85
               Top             =   2820
               Width           =   2500
            End
            Begin VB.TextBox TxtSped 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   120
               MaxLength       =   20
               TabIndex        =   55
               Top             =   390
               Width           =   2500
            End
            Begin VB.Label Label4 
               Caption         =   "&Indicador de Situação (Contas Despesas e Receitas) :"
               Height          =   450
               Left            =   90
               TabIndex        =   88
               ToolTipText     =   "Valido apenas para contas analíticas  "
               Top             =   3150
               Width           =   2235
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "&SPED ECF :"
               Height          =   210
               Left            =   120
               TabIndex        =   57
               Top             =   1080
               Width           =   810
            End
            Begin VB.Label LblSpedEcf 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   435
               Left            =   90
               TabIndex        =   59
               Top             =   1620
               Width           =   2505
            End
            Begin VB.Label LblSped 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   435
               Left            =   120
               TabIndex        =   56
               Top             =   690
               Width           =   2505
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&TERCEIROS :"
               Height          =   210
               Left            =   120
               TabIndex        =   84
               Top             =   2580
               Width           =   930
            End
            Begin VB.Label LblFCont 
               AutoSize        =   -1  'True
               Caption         =   "&FCONT :"
               Height          =   210
               Left            =   150
               TabIndex        =   54
               Top             =   150
               Width           =   600
            End
         End
         Begin VB.CommandButton CmdSaldoFirst 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":09D0
            Style           =   1  'Graphical
            TabIndex        =   82
            Top             =   1500
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoPrevious 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":129A
            Style           =   1  'Graphical
            TabIndex        =   81
            Top             =   1800
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoNext 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":1B64
            Style           =   1  'Graphical
            TabIndex        =   80
            Top             =   2100
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoLast 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":242E
            Style           =   1  'Graphical
            TabIndex        =   79
            Top             =   2400
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoCCLast 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":2CF8
            Style           =   1  'Graphical
            TabIndex        =   77
            Top             =   2400
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoCCNext 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":35C2
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   2100
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoCCPrevious 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":3E8C
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   1800
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoCCFirst 
            Height          =   300
            Left            =   -74850
            Picture         =   "FrmContPlano.frx":4756
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   1500
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.TextBox TxtUMovimento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   8
            Top             =   690
            Width           =   930
         End
         Begin VB.TextBox TxtNivel 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   3
            TabIndex        =   22
            Top             =   1370
            Width           =   580
         End
         Begin VB.TextBox TxtElementar 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   4230
            MaxLength       =   1
            TabIndex        =   10
            Top             =   690
            Width           =   250
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   315
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   20
            Top             =   1030
            Width           =   6000
         End
         Begin VB.TextBox TxtRedutor 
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
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   2
            Top             =   350
            Width           =   840
         End
         Begin MSDataGridLib.DataGrid DBGridSaldoCC 
            Bindings        =   "FrmContPlano.frx":5020
            Height          =   3700
            Left            =   -74350
            TabIndex        =   78
            Top             =   400
            Width           =   10080
            _ExtentX        =   17780
            _ExtentY        =   6535
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   16777215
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
            BeginProperty Column01 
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
            BeginProperty Column02 
               DataField       =   "MesAno"
               Caption         =   "Mês Ano"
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
               DataField       =   "SaldoInicial"
               Caption         =   "Saldo Inicial"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0,00;(0,00)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "Debito"
               Caption         =   "Debito"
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
            BeginProperty Column05 
               DataField       =   "Credito"
               Caption         =   "Credito"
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
            BeginProperty Column06 
               DataField       =   "SaldoFinal"
               Caption         =   "Saldo Final"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0,00;(0,00)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               ScrollBars      =   0
               BeginProperty Column00 
                  Alignment       =   2
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   705,26
               EndProperty
               BeginProperty Column01 
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   3495,118
               EndProperty
               BeginProperty Column02 
                  Alignment       =   2
                  ColumnWidth     =   705,26
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid DBGridSaldo 
            Bindings        =   "FrmContPlano.frx":5038
            Height          =   3700
            Left            =   -74355
            TabIndex        =   83
            Top             =   405
            Width           =   7080
            _ExtentX        =   12488
            _ExtentY        =   6535
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   16777215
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
            ColumnCount     =   5
            BeginProperty Column00 
               DataField       =   "MesAno"
               Caption         =   "Mês Ano"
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
               DataField       =   "SaldoInicial"
               Caption         =   "Saldo Inicial"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0,00;(0,00)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            BeginProperty Column02 
               DataField       =   "Debito"
               Caption         =   "Debito"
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
            BeginProperty Column03 
               DataField       =   "Credito"
               Caption         =   "Credito"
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
            BeginProperty Column04 
               DataField       =   "SaldoFinal"
               Caption         =   "Saldo Final"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0,00;(0,00)"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               ScrollBars      =   0
               BeginProperty Column00 
                  Alignment       =   2
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   705,26
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnAllowSizing=   0   'False
                  ColumnWidth     =   1200,189
               EndProperty
            EndProperty
         End
         Begin Threed.SSCommand CmdClassificacao 
            Height          =   320
            Left            =   7500
            TabIndex        =   86
            ToolTipText     =   "Filtro Dinamico"
            Top             =   690
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   564
            _StockProps     =   78
            BevelWidth      =   0
            AutoSize        =   1
            Picture         =   "FrmContPlano.frx":5050
         End
         Begin Threed.SSCommand CmdImprimirSaldo 
            Height          =   300
            Left            =   -74850
            TabIndex        =   91
            ToolTipText     =   "Imprimir"
            Top             =   2850
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   1
            Outline         =   0   'False
            Picture         =   "FrmContPlano.frx":55EA
         End
         Begin Threed.SSCommand CmdImprimirSaldoCC 
            Height          =   300
            Left            =   -74850
            TabIndex        =   92
            ToolTipText     =   "Imprimir"
            Top             =   2850
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   1
            Outline         =   0   'False
            Picture         =   "FrmContPlano.frx":5B84
         End
         Begin VB.Label LblCtaDinamicaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3045
            TabIndex        =   35
            Top             =   1680
            Width           =   4740
         End
         Begin VB.Label LblCtaDinamicaIRDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   37
            Top             =   2023
            Width           =   4335
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica PJ (350A) :"
            Height          =   210
            Left            =   90
            TabIndex        =   38
            Top             =   2366
            Width           =   1785
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica Presum. (P200) :"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   90
            TabIndex        =   41
            Top             =   2709
            Width           =   2175
         End
         Begin VB.Label LblCtaDinamicaPresDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   43
            Top             =   2709
            Width           =   4335
         End
         Begin VB.Label LblCtaDinamicaPrIrDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   46
            Top             =   3053
            Width           =   4335
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica Pres.IR (P300) :"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   90
            TabIndex        =   44
            Top             =   3053
            Width           =   2100
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica Pres.CS (P400) :"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   90
            TabIndex        =   47
            Top             =   3398
            Width           =   2175
         End
         Begin VB.Label LblCtaDinamicaPrCsDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   49
            Top             =   3398
            Width           =   4335
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica Pres.CSLL (P500) :"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   90
            TabIndex        =   50
            Top             =   3743
            Width           =   2355
         End
         Begin VB.Label LblCtaDinamicaPrCsllDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   52
            Top             =   3743
            Width           =   4335
         End
         Begin VB.Label LblCtaDinamicaPJDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   340
            Left            =   3435
            TabIndex        =   40
            Top             =   2366
            Width           =   4335
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "&C.Dinâmica Custo (L210) :"
            Height          =   210
            Left            =   100
            TabIndex        =   33
            Top             =   1680
            Width           =   1875
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "&Cta.Dinâmica IR (300A) :"
            Height          =   210
            Left            =   90
            TabIndex        =   90
            Top             =   2025
            Width           =   1755
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "B:"
            Height          =   210
            Left            =   7290
            TabIndex        =   31
            ToolTipText     =   "Valido apenas para contas analíticas  "
            Top             =   1370
            Width           =   150
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "&e-Lacs A:"
            Height          =   210
            Left            =   6240
            TabIndex        =   29
            ToolTipText     =   "Valido apenas para contas analíticas  "
            Top             =   1370
            Width           =   720
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "B:"
            Height          =   210
            Left            =   5730
            TabIndex        =   27
            ToolTipText     =   "Valido apenas para contas analíticas  "
            Top             =   1370
            Width           =   150
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "&e-Lalur A:"
            Height          =   210
            Left            =   4710
            TabIndex        =   25
            ToolTipText     =   "Valido apenas para contas analíticas  "
            Top             =   1370
            Width           =   720
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "&Exclusiva da Empresa :"
            Height          =   210
            Left            =   4890
            TabIndex        =   5
            Top             =   350
            Width           =   1680
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "&Conta/Natureza :"
            Height          =   210
            Left            =   2800
            TabIndex        =   3
            Top             =   350
            Width           =   1500
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "&Cnpj Cpf :"
            Height          =   210
            Left            =   2430
            TabIndex        =   23
            Top             =   1370
            Width           =   705
         End
         Begin VB.Label LblUMmovimento 
            AutoSize        =   -1  'True
            Caption         =   "&Ultimo Movimento :"
            Height          =   195
            Left            =   100
            TabIndex        =   7
            Top             =   690
            Width           =   1350
         End
         Begin VB.Label LblNivel 
            AutoSize        =   -1  'True
            Caption         =   "&Nível :"
            Height          =   195
            Left            =   100
            TabIndex        =   21
            Top             =   1370
            Width           =   480
         End
         Begin VB.Label LblElementar 
            AutoSize        =   -1  'True
            Caption         =   "&Sintética/Analítica:"
            Height          =   210
            Left            =   2880
            TabIndex        =   9
            Top             =   690
            Width           =   1320
         End
         Begin VB.Label LblDescricao 
            AutoSize        =   -1  'True
            Caption         =   "&Descrição :"
            Height          =   195
            Left            =   100
            TabIndex        =   19
            Top             =   1030
            Width           =   810
         End
         Begin VB.Label LblClassificacao 
            AutoSize        =   -1  'True
            Caption         =   "&Classificação :"
            Height          =   195
            Left            =   4500
            TabIndex        =   11
            Top             =   690
            Width           =   1020
         End
         Begin VB.Label LblRedutor 
            AutoSize        =   -1  'True
            Caption         =   "&Redutor :"
            Height          =   195
            Left            =   100
            TabIndex        =   1
            Top             =   350
            Width           =   660
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   90
         TabIndex        =   60
         Top             =   5150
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
         Picture         =   "FrmContPlano.frx":611E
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
         Picture         =   "FrmContPlano.frx":6870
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
         Picture         =   "FrmContPlano.frx":6FC2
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
         Picture         =   "FrmContPlano.frx":7714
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
         Picture         =   "FrmContPlano.frx":7E66
      End
      Begin VB.OptionButton OptRedutor 
         Caption         =   "Redutor"
         Height          =   195
         Left            =   5535
         TabIndex        =   67
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptDescricao 
         Caption         =   "Descrição"
         Height          =   195
         Left            =   9480
         TabIndex        =   68
         Top             =   5220
         Width           =   1350
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   -30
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
               Picture         =   "FrmContPlano.frx":8400
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":871C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":8A38
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":8D54
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":9630
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":994C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":9DA0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":A1F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlano.frx":A510
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.OptionButton OptClassificacao 
         Caption         =   "Classificação"
         Height          =   195
         Left            =   7170
         TabIndex        =   70
         Top             =   5220
         Width           =   1350
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10650
         TabIndex        =   72
         ToolTipText     =   "EFETIVAR"
         Top             =   4530
         Visible         =   0   'False
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContPlano.frx":A82A
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   780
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
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "CODIGO-DESCRICAO"
         BeginProperty Font 
            Name            =   "Courier"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   195
         Left            =   120
         TabIndex        =   73
         Top             =   4680
         Width           =   11040
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   69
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
         NumButtons      =   10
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
            Key             =   "CmdDuplica"
            Object.ToolTipText     =   "Duplicar Plano de Contas da Empresa 01"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmContPlano"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim Redutor As String
Dim TabelaCriada As String
Dim TblContPlano As Recordset
Dim TblContPlanoAux As Recordset
Dim EmpresaBasica As String
'*********************************************************************************************************************************
'************************************************** Saldo ************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridContPlanoSaldo As Recordset
Attribute TblGridContPlanoSaldo.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** SaldoCC **********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridContPlanoSaldoCC As Recordset
Attribute TblGridContPlanoSaldoCC.VB_VarHelpID = -1
Dim TxtReferenciaClickOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + AspTip + "00000-0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO ContPlano (" + Chr(13)
        SQL = SQL + "Redutor," + Chr(13)
        SQL = SQL + "Classificacao," + Chr(13)
        SQL = SQL + "Descricao," + Chr(13)
        SQL = SQL + "Elementar," + Chr(13)
        SQL = SQL + "IndSit," + Chr(13)
        SQL = SQL + "Nivel," + Chr(13)
        SQL = SQL + "CnpjCpf," + Chr(13)
        SQL = SQL + "UMovimento," + Chr(13)
        SQL = SQL + "Empresa," + Chr(13)
        SQL = SQL + "Grupo," + Chr(13)
        SQL = SQL + "GrupoGeral)" + Chr(13)
        SQL = SQL + "VALUES (" + Chr(13)
        SQL = SQL + AspTip + "00000-0" + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "             " + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "             " + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("E") + "," + Chr(13)
        SQL = SQL + MSqlStr(" ") + "," + Chr(13)
        SQL = SQL + AspTip + "000" + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "00000000000000" + AspTip + "," + Chr(13)
        SQL = SQL + MSqlDat("01/01/2000") + "," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + AspTip + "000001" + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "0" + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* Saldo ************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContPlanoSaldoTmp"
    IndiceTmp = "MesAno"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* Saldo ************************************************************************
    '****************************************************************************************************************************
    Set TblGridContPlanoSaldo = New Recordset
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '********************************************* SaldoCC **********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "ContPlanoSaldoCCTmp"
    IndiceTmp = "CCusto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* SaldoCC **********************************************************************
    '****************************************************************************************************************************
    Set TblGridContPlanoSaldoCC = New Recordset
    '****************************************************************************************************************************
    TxtConta.AddItem ("01 Ativo")
    TxtConta.AddItem ("02 Passivo")
    TxtConta.AddItem ("03 Patrimonio Líquido")
    TxtConta.AddItem ("04 Resultado")
    TxtConta.AddItem ("05 Compensação")
    TxtConta.AddItem ("09 Outras")
    '****************************************************************************************************************************
    SQL = " SELECT P.Empresa,E.Fantasia" + Chr(13)
    SQL = SQL + " FROM   ContPlano P,CadEmpresa E" + Chr(13)
    SQL = SQL + " WHERE  P.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND    P.Empresa IN (SELECT Empresa FROM CadEmpresaGrupo WHERE Sistema = 'CONTABILIDADE')" + Chr(13)
    SQL = SQL + " GROUP BY P.Empresa,E.Fantasia"
    SQL = SQL + " ORDER BY P.Empresa"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEmp.EOF) Then
       TblConsEmp.MoveFirst
       TxtPadrao.AddItem ("00 TODAS EMPRESAS")
       While Not (TblConsEmp.EOF)
            TxtPadrao.AddItem (TblConsEmp("Empresa") + " " + TblConsEmp("Fantasia"))
            TblConsEmp.MoveNext
         Wend
    End If
    Set TblConsEmp = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    SQL = " SELECT Empresa AS Codigo FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + " WHERE Sistema = 'CONTABILIDADE'" + Chr(13)
    SQL = SQL + " AND Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If (TblConsEmp.EOF) Then
        MsgBox "Para a Empresa " + TblWorkEmp("Empresa") + ", não existe uma empresa associada." + Chr(13) + "Vincule em: Cadastro Padrão -> Cadastro de Empresas -> Grupos de Empresas.", vbInformation, "Atenção !!!"
        Desativa_Campos
        Exit Sub
    Else
        EmpresaBasica = TblConsEmp("Codigo")
    End If
    Set TblConsEmp = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE ContPlano SET" + Chr(13)
    SQL = SQL + " Padrao = '00'"
    SQL = SQL + " WHERE Padrao IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FraClassificacao.Left = 4350
    FraClassificacao.Top = 1440
    FraClassificacao.Visible = False
    '****************************************************************************************************************************
    AjustarPlano
    '****************************************************************************************************************************
    'AjustarClassificacao
    '****************************************************************************************************************************
    Me.Show
    Ativa_Botao
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub TestaDuplicacao()
     '*************************************************************************************************************************************
      SQL = " SELECT DISTINCT Empresa" + Chr(13)
      SQL = SQL + " FROM   ContPlano" + Chr(13)
      SQL = SQL + " WHERE  Empresa <> " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + " ORDER BY Empresa"
      Set TblConsEmpDupl = AbreTabela.SqlSELECT(SQL)
      If Not (TblConsEmpDupl.EOF) Then
         TblConsEmpDupl.MoveFirst
         While Not (TblConsEmpDupl.EOF)
            '*************************************************************************************************************************************
            SQL = " SELECT Redutor, Classificacao, Descricao, Elementar, Nivel, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll" + Chr(13)
            SQL = SQL + " FROM   ContPlano" + Chr(13)
            SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            Set TblContPlanoDif = AbreTabela.SqlSELECT(SQL)
            If Not (TblContPlanoDif.EOF) Then
               DuplicarPlano (TblConsEmpDupl("Empresa"))
            End If
            Set TblContPlanoDif = Nothing
            '********************************************************************************************************************************
            TblConsEmpDupl.MoveNext
         Wend
      End If
      Set TblConsEmpDupl = Nothing
End Sub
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
    TlbOpcoes.Buttons(8).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptRedutor.Visible = False
    OptClassificacao.Visible = False
    OptDescricao.Visible = False
    OptRedutor.Value = False
    OptDescricao.Value = False
    OptClassificacao.Value = False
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
    TlbOpcoes.Buttons(8).Enabled = False
    TlbOpcoes.Buttons(10).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRedutor.Enabled = True
    TxtConta.Enabled = True
    TxtPadrao.Enabled = True
    TxtClassificacao.Enabled = True
    TxtSped.Enabled = True
    TxtSpedEcf.Enabled = True
    TxtContabilidade.Enabled = True
    TxtDescricao.Enabled = True
    TxtElementar.Enabled = True
    TxtIndSit.Enabled = True
    TxtNivel.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtLalur.Enabled = True
    TxtLalurB.Enabled = True
    TxtLacs.Enabled = True
    TxtLacsB.Enabled = True
    TxtCtaDinamica.Enabled = True
    TxtCtaDinamicaIR.Enabled = True
    TxtCtaDinamicaPJ.Enabled = True
    TxtCtaDinamicaPres.Enabled = True
    TxtCtaDinamicaPrIr.Enabled = True
    TxtCtaDinamicaPrCs.Enabled = True
    TxtCtaDinamicaPrCsll.Enabled = True
    TxtUMovimento.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRedutor.Enabled = False
    TxtConta.Enabled = False
    TxtPadrao.Enabled = False
    TxtClassificacao.Enabled = False
    TxtSped.Enabled = False
    TxtSpedEcf.Enabled = False
    TxtContabilidade.Enabled = False
    TxtDescricao.Enabled = False
    TxtElementar.Enabled = False
    TxtIndSit.Enabled = False
    TxtNivel.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtLalur.Enabled = False
    TxtLalurB.Enabled = False
    TxtLacs.Enabled = False
    TxtLacsB.Enabled = False
    TxtCtaDinamica.Enabled = False
    TxtCtaDinamicaIR.Enabled = False
    TxtCtaDinamicaPJ.Enabled = False
    TxtCtaDinamicaPres.Enabled = False
    TxtCtaDinamicaPrIr.Enabled = False
    TxtCtaDinamicaPrCs.Enabled = False
    TxtCtaDinamicaPrCsll.Enabled = False
    TxtUMovimento.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Redutor = " + AspTip + TblContPlano("Redutor") + AspTip
    Set TblContPlanoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContPlanoAux("Redutor"))) Then TxtRedutor = Trim(TblContPlanoAux("Redutor")) Else TxtRedutor = ""
    If Not (IsNull(TblContPlanoAux("Conta"))) Then TxtConta = Trim(TblContPlanoAux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblContPlanoAux("Padrao"))) Then TxtPadrao = Trim(TblContPlanoAux("Padrao")) Else TxtPadrao = ""
    If Not (IsNull(TblContPlanoAux("Classificacao"))) Then TxtClassificacao = Trim(TblContPlanoAux("Classificacao")) Else TxtClassificacao = ""
    If Not (IsNull(TblContPlanoAux("Sped"))) Then TxtSped = Trim(TblContPlanoAux("Sped")) Else TxtSped = ""
    If Not (IsNull(TblContPlanoAux("SpedEcf"))) Then TxtSpedEcf = Trim(TblContPlanoAux("SpedEcf")) Else TxtSpedEcf = ""
    If Not (IsNull(TblContPlanoAux("Contabilidade"))) Then TxtContabilidade = Trim(TblContPlanoAux("Contabilidade")) Else TxtContabilidade = ""
    If Not (IsNull(TblContPlanoAux("Descricao"))) Then TxtDescricao = Trim(TblContPlanoAux("Descricao")) Else TxtDescricao = ""
    If Not (IsNull(TblContPlanoAux("Elementar"))) Then TxtElementar = Trim(TblContPlanoAux("Elementar")) Else TxtElementar = ""
    If Not (IsNull(TblContPlanoAux("IndSit"))) Then TxtIndSit = Trim(TblContPlanoAux("IndSit")) Else TxtIndSit = ""
    If Not (IsNull(TblContPlanoAux("Nivel"))) Then TxtNivel = Trim(TblContPlanoAux("Nivel")) Else TxtNivel = ""
    If Not (IsNull(TblContPlanoAux("CnpjCpf"))) Then TxtCnpjCpf = Trim(TblContPlanoAux("CnpjCpf")) Else TxtCnpjCpf = ""
    If Not (IsNull(TblContPlanoAux("Lalur"))) Then TxtLalur = Trim(TblContPlanoAux("Lalur")) Else TxtLalur = ""
    If Not (IsNull(TblContPlanoAux("LalurB"))) Then TxtLalurB = Trim(TblContPlanoAux("LalurB")) Else TxtLalurB = ""
    If Not (IsNull(TblContPlanoAux("Lacs"))) Then TxtLacs = Trim(TblContPlanoAux("Lacs")) Else TxtLacs = ""
    If Not (IsNull(TblContPlanoAux("LacsB"))) Then TxtLacsB = Trim(TblContPlanoAux("LacsB")) Else TxtLacsB = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamica"))) Then TxtCtaDinamica = Trim(TblContPlanoAux("CtaDinamica")) Else TxtCtaDinamica = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaIR"))) Then TxtCtaDinamicaIR = Trim(TblContPlanoAux("CtaDinamicaIR")) Else TxtCtaDinamicaIR = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaPJ"))) Then TxtCtaDinamicaPJ = Trim(TblContPlanoAux("CtaDinamicaPJ")) Else TxtCtaDinamicaPJ = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaPres"))) Then TxtCtaDinamicaPres = Trim(TblContPlanoAux("CtaDinamicaPres")) Else TxtCtaDinamicaPres = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaPrIr"))) Then TxtCtaDinamicaPrIr = Trim(TblContPlanoAux("CtaDinamicaPrIr")) Else TxtCtaDinamicaPrIr = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaPrCs"))) Then TxtCtaDinamicaPrCs = Trim(TblContPlanoAux("CtaDinamicaPrCs")) Else TxtCtaDinamicaPrCs = ""
    If Not (IsNull(TblContPlanoAux("CtaDinamicaPrCsll"))) Then TxtCtaDinamicaPrCsll = Trim(TblContPlanoAux("CtaDinamicaPrCsll")) Else TxtCtaDinamicaPrCsll = ""
    If Not (IsNull(TblContPlanoAux("UMovimento"))) Then TxtUMovimento = Trim(TblContPlanoAux("UMovimento")) Else TxtUMovimento = ""
    If TxtElementar = "B" Then TxtElementar = "S"
    If TxtElementar = "E" Then TxtElementar = "A"
    Redutor = TxtRedutor
    LblNavega
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DescricaoCtaDinamica
    DescricaoCtaDinamicaIR
    DescricaoCtaDinamicaPJ
    DescricaoCtaDinamicaPres
    DescricaoCtaDinamicaPrIr
    DescricaoCtaDinamicaPrCs
    DescricaoCtaDinamicaPrCsll
    DescricaoSped
    DescricaoSpedEcf
    DisplaySaldo
    DisplaySaldoCC
End Sub
Private Sub LblNavega()
    LblNavegacao = TxtRedutor + "   " + TxtDescricao + "  "
    If TxtElementar <> "" Then LblNavegacao = LblNavegacao + "[" + TxtElementar + "]"
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRedutor Then Exit Sub
    TabelaCriada = TxtRedutor
    '****************************************************************************************************************************
    '********************************************* Saldo ************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContPlanoSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContPlanoSaldoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr(TxtRedutor) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* SaldoCC **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE ContPlanoSaldoCCTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContPlanoSaldoCCTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCC " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr(TxtRedutor) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If TxtElementar = "S" Then TxtElementar = "B"
    If TxtElementar = "A" Then TxtElementar = "E"
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Redutor": CpoTxt(NCpo) = TxtRedutor: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Padrao": CpoTxt(NCpo) = PFormat(TxtPadrao, "##"): CpoMas(NCpo) = "##"
    If Opcao = "I" Then
       NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "A2"
    End If
    NCpo = NCpo + 1: Cpo(NCpo) = "Classificacao": CpoTxt(NCpo) = TxtClassificacao: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped": CpoTxt(NCpo) = TxtSped: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "SpedEcf": CpoTxt(NCpo) = TxtSpedEcf: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Contabilidade": CpoTxt(NCpo) = TxtContabilidade: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Elementar": CpoTxt(NCpo) = TxtElementar: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndSit": CpoTxt(NCpo) = TxtIndSit: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nivel": CpoTxt(NCpo) = TxtNivel: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpf": CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lalur": CpoTxt(NCpo) = TxtLalur: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "LalurB": CpoTxt(NCpo) = TxtLalurB: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lacs": CpoTxt(NCpo) = TxtLacs: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "LacsB": CpoTxt(NCpo) = TxtLacsB: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamica": CpoTxt(NCpo) = TxtCtaDinamica: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaIR": CpoTxt(NCpo) = TxtCtaDinamicaIR: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaPJ": CpoTxt(NCpo) = TxtCtaDinamicaPJ: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaPres": CpoTxt(NCpo) = TxtCtaDinamicaPres: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaPrIr": CpoTxt(NCpo) = TxtCtaDinamicaPrIr: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaPrCs": CpoTxt(NCpo) = TxtCtaDinamicaPrCs: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaDinamicaPrCsll": CpoTxt(NCpo) = TxtCtaDinamicaPrCsll: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "UMovimento": CpoTxt(NCpo) = TxtUMovimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo": CpoTxt(NCpo) = Left(TxtClassificacao, 6): CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "GrupoGeral": CpoTxt(NCpo) = Left(TxtClassificacao, 1): CpoMas(NCpo) = "#"
    If Opcao = "E" Then
        '****************************************************************************************************************************
        '********************************************* Saldo ************************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE ContPlanoSaldo WHERE Redutor=" + MSqlStr(TxtRedutor)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* SaldoCC **********************************************************************
        '****************************************************************************************************************************
        SQL = "DELETE ContPlanoSaldoCC WHERE Redutor=" + MSqlStr(TxtRedutor)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContPlano WHERE Redutor=" + MSqlStr(TxtRedutor)
        AbreTabela.SqlSELECT (SQL)
        TestaDuplicacao
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Max(Redutor) FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Redutor=" + MSqlStr(TxtRedutor)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRedutor = 0
        If Not (TblCons.EOF) Then MaxRedutor = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Redutor=" + MSqlStr(TxtRedutor)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(Left(TxtRedutor, 5)) < Val(Left(MaxRedutor, 5)) Then TxtRedutor = MaxRedutor
            TxtRedutor = CStr(Val(Left(TxtRedutor, 5)) + 1)
            MascTip = "#####": MascCpo = TxtRedutor: Mascara: TxtRedutor = MascRet + "-0"
            TxtRedutor = MCalcDac(TxtRedutor)
            CpoTxt(1) = TxtRedutor
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContPlano(" + Chr(13)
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
        MsgBox "Conta " + TxtRedutor + " incluida com sucesso...", vbInformation, "Atenção !!!"
        Limpa_Campos
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        If Mult = True Then
            '********************************************************************************************************************
            '************************************* Saldo ************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE ContPlanoSaldoTmp SET Redutor = " + MSqlStr(TxtRedutor)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* SaldoCC **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE ContPlanoSaldoCCTmp SET Redutor = " + MSqlStr(TxtRedutor)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** Saldo ************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO ContPlanoSaldo "
        SQL = SQL + " SELECT * FROM ContPlanoSaldoTmp WHERE Redutor=" + MSqlStr(TxtRedutor)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SaldoCC **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO ContPlanoSaldoCC "
        SQL = SQL + " SELECT * FROM ContPlanoSaldoCCTmp WHERE Redutor=" + MSqlStr(TxtRedutor)
        AbreTabela.SqlSELECT (SQL)
        TestaDuplicacao
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContPlano SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Redutor=" + AspTip + Redutor + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** Saldo ************************************************************************
        '************************************************************************************************************************
        SQL = " SELECT * FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtRedutor) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            SQL = "INSERT INTO ContPlanoSaldo "
            SQL = SQL + " SELECT * FROM ContPlanoSaldoTmp WHERE Redutor=" + MSqlStr(TxtRedutor)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        '***************************************** SaldoCC **********************************************************************
        '************************************************************************************************************************
        SQL = " SELECT * FROM ContPlanoSaldoCC " + Chr(13)
        SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtRedutor) + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            SQL = "INSERT INTO ContPlanoSaldoCC "
            SQL = SQL + " SELECT * FROM ContPlanoSaldoCCTmp WHERE Redutor=" + MSqlStr(TxtRedutor)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        TestaDuplicacao
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtRedutor = ""
    TxtConta = ""
    TxtPadrao = ""
    TxtClassificacao = ""
    TxtSped = ""
    TxtSpedEcf = ""
    LblSped.Caption = ""
    LblSpedEcf.Caption = ""
    TxtContabilidade = ""
    TxtDescricao = ""
    TxtElementar = ""
    TxtIndSit = ""
    TxtNivel = ""
    TxtCnpjCpf = ""
    TxtLalur = ""
    TxtLalurB = ""
    TxtLacs = ""
    TxtLacsB = ""
    TxtCtaDinamica = ""
    TxtCtaDinamicaIR = ""
    TxtCtaDinamicaPJ = ""
    TxtCtaDinamicaPres = ""
    TxtCtaDinamicaPrIr = ""
    TxtCtaDinamicaPrCs = ""
    TxtCtaDinamicaPrCsll = ""
    LblCtaDinamicaDescricao = ""
    LblCtaDinamicaIRDescricao = ""
    LblCtaDinamicaPJDescricao = ""
    LblCtaDinamicaPresDescricao = ""
    LblCtaDinamicaPrIrDescricao = ""
    LblCtaDinamicaPrCsDescricao = ""
    LblCtaDinamicaPrCsllDescricao = ""
    TxtUMovimento = ""
    LblNavegacao = ""
    FocoPoint = False
    TxtRedutor.BackColor = &H80000005
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    '********************************************* Saldo ************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContPlanoSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContPlanoSaldo.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContPlanoSaldo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldo.DataSource = TblGridContPlanoSaldo
    '****************************************************************************************************************************
    '********************************************* SaldoCC **********************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE ContPlanoSaldoCCTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContPlanoSaldoCC.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContPlanoSaldoCC.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldoCC.DataSource = TblGridContPlanoSaldoCC
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If TxtRedutor = "" Then Exit Sub
    If TxtClassificacao = "" Then TxtClassificacao.SetFocus: Exit Sub
   'If TxtSped = "" Then TxtSped.SetFocus: Exit Sub
    If TxtSpedEcf = "" Then TxtSpedEcf.SetFocus: Exit Sub
    If (TxtConta = "" And (Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2" Or Left(TxtClassificacao, 1) = "3" Or Left(TxtClassificacao, 1) = "4" Or Left(TxtClassificacao, 1) = "5")) Then
        TxtConta.SetFocus
        Exit Sub
    End If
    'If TxtContabilidade = "" Then TxtContabilidade.SetFocus: Exit Sub
    If TxtDescricao = "" Then TxtDescricao.SetFocus: Exit Sub
    If TxtElementar = "" Then TxtElementar.SetFocus: Exit Sub
    If Not (Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2") Then
        If Not (TxtIndSit = "D" Or TxtIndSit = "R" Or TxtIndSit = "P" Or TxtIndSit = "N") Then
            TxtIndSit.SetFocus
            Exit Sub
        End If
    Else
        TxtIndSit = ""
    End If
    If TxtNivel = "" Then TxtNivel.SetFocus: Exit Sub
    'If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    'If TxtLalur = "" Then TxtLalur.SetFocus: Exit Sub
    'If TxtLalurB = "" Then TxtLalurB.SetFocus: Exit Sub
    'If TxtLacs = "" Then TxtLacs.SetFocus: Exit Sub
    'If TxtLacsB = "" Then TxtLacsB.SetFocus: Exit Sub
    'If TxtCtaDinamica = "" Then TxtCtaDinamica.SetFocus: Exit Sub
    'If TxtCtaDinamicaIR = "" Then TxtCtaDinamicaIR.SetFocus: Exit Sub
    'If TxtCtaDinamicaPJ = "" Then TxtCtaDinamicaPJ.SetFocus: Exit Sub
    'If TxtCtaDinamicaPres = "" Then TxtCtaDinamicaPres.SetFocus: Exit Sub
    'If TxtCtaDinamicaPrIr = "" Then TxtCtaDinamicaPrIr.SetFocus: Exit Sub
    'If TxtCtaDinamicaPrCs = "" Then TxtCtaDinamicaPrCs.SetFocus: Exit Sub
    'If TxtCtaDinamicaPrCsll = "" Then TxtCtaDinamicaPrCsll.SetFocus: Exit Sub
    'If TxtUMovimento = "" Then TxtUMovimento.SetFocus: Exit Sub
    If MNull(TxtLalur) <> "" And MNull(TxtCtaDinamicaIR) = "" Then
       MsgBox "Parte A do Lalur preencida - Obrigatório preencher M300A", vbExclamation, "Atenção !!!"
       TxtCtaDinamicaIR.SetFocus: Exit Sub
    End If
    If MNull(TxtLacs) <> "" And MNull(TxtCtaDinamicaPJ) = "" Then
       MsgBox "Parte A do Lacs preencida - Obrigatório preencher M350A", vbExclamation, "Atenção !!!"
       TxtCtaDinamicaPJ.SetFocus: Exit Sub
    End If
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TxtElementar = "S" Then
        TabNavegacao.Tab = 0
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    TxtRedutor.ToolTipText = ""
    If TblWorkEmp("Empresa") <> EmpresaBasica Then
        If Not (Button.Key = "CmdListar" Or Button.Key = "CmdVerificar" Or Button.Key = "CmdConsultar" Or Button.Key = "CmdListar" Or Button.Key = "CmdGrid" Or Button.Key = "CmdDuplica" Or Button.Key = "CmdSair") Then
            MsgBox "Opção válida somente para a empresa " + EmpresaBasica, vbInformation, "Atenção !!!"
            Exit Sub
        End If
    End If
    CmdOkEfetivar.Visible = False
    If Button.Key = "CmdIncluir" Then
        CmdOkEfetivar.Visible = True
        Opcao = "I"
        TxtRedutor.ToolTipText = "Duplo Click para Trazer o Proximo"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        CmdOkEfetivar.Visible = True
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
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
        OptRedutor.Visible = True
        OptClassificacao.Visible = True
        OptDescricao.Visible = True
        Navega.Visible = True
        OptRedutor.SetFocus
    End If
    
    
    If Button.Key = "CmdListar" Then
        FrmContPlanoRel.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContPlano.Show
    End If
    If Button.Key = "CmdDuplica" Then
        If TblWorkEmp("Empresa") = "01" Then
            Me.Hide
            MsgBox "Selecione Empresa Diferente de 01", vbExclamation, "Atenção !!!"
            FrmMnuWorkEmp.Show
            Unload Me
            Exit Sub
        End If
        DuplicarPlano (TblWorkEmp("Empresa"))
        Exit Sub
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Function DuplicarPlano(ByVal Empresa As String)
    Titulo = Me.Caption
    Me.Caption = "AJUSTANDO PLANO DE CONTAS DA EMPRESA : " + Empresa
    FraPrincipal.Visible = False
    Desativa_Botao
    Screen.MousePointer = vbHourglass
    '*************************************************************************************************************************************
    SQL = " INSERT INTO ContPlano (Empresa, Redutor, Padrao, Classificacao, Descricao, Elementar, Nivel, UMovimento, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll)" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(Empresa) + " AS Empresa, Redutor, Padrao, Classificacao, Descricao, Elementar, Nivel, UMovimento, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll" + Chr(13)
    SQL = SQL + " FROM  (" + Chr(13)
    SQL = SQL + "        SELECT Redutor, Padrao, Classificacao, Descricao, Elementar, Nivel, UMovimento, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll" + Chr(13)
    SQL = SQL + "        FROM   ContPlano" + Chr(13)
    SQL = SQL + "        WHERE  Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + "        AND    Redutor NOT IN (SELECT Redutor FROM ContPlano WHERE  Empresa = " + MSqlStr(Empresa) + ")" + Chr(13)
    SQL = SQL + "       ) A"
    AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************************************************************
    '*************************************************************************************************************************************
    SQL = " SELECT Redutor, Padrao, Classificacao, Descricao, Elementar, Nivel, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll" + Chr(13)
    SQL = SQL + " FROM   ContPlano" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT Redutor, Padrao, Classificacao, Descricao, Elementar, Nivel, Grupo, GrupoGeral, Sped, SpedEcf, Contabilidade, IndsIt, Conta, CnpjCpf, Lalur, Lalurb, Lacs, Lacsb, CtaDinamica, CtaDinamicaIR, CtaDinamicaPJ, CtaDinamicaPres, CtaDinamicaPrIr, CtaDinamicaPrCs, CtaDinamicaPrCsll" + Chr(13)
    SQL = SQL + " FROM   ContPlano" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(Empresa) + Chr(13)
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    If Not (TblContPlano.EOF) Then
       TblContPlano.MoveFirst
       While Not (TblContPlano.EOF)
          '********************************************************************************************************************************
          SQL = " UPDATE ContPlano SET" + Chr(13)
          SQL = SQL + " Padrao  = " + MSqlStr(TblContPlano("Padrao")) + "," + Chr(13)
          SQL = SQL + " Classificacao  = " + MSqlStr(TblContPlano("Classificacao")) + "," + Chr(13)
          SQL = SQL + " Descricao  = " + MSqlStr(TblContPlano("Descricao")) + "," + Chr(13)
          SQL = SQL + " Elementar  = " + MSqlStr(TblContPlano("Elementar")) + "," + Chr(13)
          SQL = SQL + " Nivel  = " + MSqlStr(TblContPlano("Nivel")) + "," + Chr(13)
          SQL = SQL + " Grupo  = " + MSqlStr(TblContPlano("Grupo")) + "," + Chr(13)
          SQL = SQL + " GrupoGeral  = " + MSqlStr(TblContPlano("GrupoGeral")) + "," + Chr(13)
          SQL = SQL + " Sped  = " + MSqlStr(TblContPlano("Sped")) + "," + Chr(13)
          SQL = SQL + " SpedEcf  = " + MSqlStr(TblContPlano("SpedEcf")) + "," + Chr(13)
          SQL = SQL + " Contabilidade  = " + MSqlStr(TblContPlano("Contabilidade")) + "," + Chr(13)
          SQL = SQL + " IndsIt  = " + MSqlStr(TblContPlano("IndsIt")) + "," + Chr(13)
          SQL = SQL + " Conta  = " + MSqlStr(TblContPlano("Conta")) + "," + Chr(13)
          SQL = SQL + " CnpjCpf  = " + MSqlStr(TblContPlano("CnpjCpf")) + "," + Chr(13)
          SQL = SQL + " Lalur  = " + MSqlStr(TblContPlano("Lalur")) + "," + Chr(13)
          SQL = SQL + " Lalurb  = " + MSqlStr(TblContPlano("Lalurb")) + "," + Chr(13)
          SQL = SQL + " Lacs  = " + MSqlStr(TblContPlano("Lacs")) + "," + Chr(13)
          SQL = SQL + " Lacsb  = " + MSqlStr(TblContPlano("Lacsb")) + "," + Chr(13)
          SQL = SQL + " CtaDinamica  = " + MSqlStr(TblContPlano("CtaDinamica")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaIR  = " + MSqlStr(TblContPlano("CtaDinamicaIR")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaPJ  = " + MSqlStr(TblContPlano("CtaDinamicaPJ")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaPres  = " + MSqlStr(TblContPlano("CtaDinamicaPres")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaPrIr  = " + MSqlStr(TblContPlano("CtaDinamicaPrIr")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaPrCs  = " + MSqlStr(TblContPlano("CtaDinamicaPrCs")) + "," + Chr(13)
          SQL = SQL + " CtaDinamicaPrCsll  = " + MSqlStr(TblContPlano("CtaDinamicaPrCsll")) + " " + Chr(13)
          SQL = SQL + " WHERE  Empresa = " + MSqlStr(Empresa) + Chr(13)
          SQL = SQL + " AND    Redutor = " + MSqlStr(TblContPlano("Redutor"))
          AbreTabela.SqlSELECT (SQL)
          '********************************************************************************************************************************
          TblContPlano.MoveNext
       Wend
      End If
      Set TblContPlano = Nothing
      '*************************************************************************************************************************************
1000
      Screen.MousePointer = 0
      FraPrincipal.Visible = True
      Ativa_Botao
      Me.Caption = Titulo
End Function
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Redutor <> TxtRedutor Then
            SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Redutor=" + MSqlStr(TxtRedutor)
            Set TblContPlano = AbreTabela.SqlSELECT(SQL)
            If Not (TblContPlano.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtRedutor.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    OptRedutor_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If Opcao <> "I" Then
        Limpa_Campos
    End If
10
    Gravar.Enabled = False
    On Error Resume Next
    TxtRedutor.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblContPlano.MoveFirst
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
    If TblContPlano.BOF Then Exit Sub
    TblContPlano.MovePrevious
    If TblContPlano.BOF Then Exit Sub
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
    If TblContPlano.EOF Then Exit Sub
    TblContPlano.MoveNext
    If TblContPlano.EOF Then Exit Sub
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
    TblContPlano.MoveLast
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
    Navega.SelStart = TblContPlano.AbsolutePosition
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
    TblContPlano.MoveFirst
    TblContPlano.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRedutor_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Redutor"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRedutor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptDescricao_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Descricao"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptClassificacao_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Classificacao"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRedutor_DblClick()
'    If Opcao = "I" Then
'        Screen.MousePointer = vbHourglass
'        TxtRedutor = PSqlCodDisp("ContPlano", "Redutor")
'        Screen.MousePointer = 0
'    End If
    If (TxtRedutor <> "" And Mid(TxtRedutor, 6, 1) <> "-") Or TxtRedutor = "00000-0" Then
      TxtRedutor = ""
    End If
End Sub
Private Sub TxtRedutor_GotFocus()
    MensStatusBar "[F1]-Grid"
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        TxtRedutor = PSqlCodDisp("ContPlano", "Redutor")
        Screen.MousePointer = 0
    End If
    TxtRedutor.SelStart = 0
    TxtRedutor.SelLength = Len(TxtRedutor)
    TxtRedutor.BackColor = &H80000016
End Sub
Private Sub TxtRedutor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRedutor = ""
        FocoPoint = True
        Set Foco = Me.TxtRedutor
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRedutor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRedutor_LostFocus()
    If TxtReferenciaClickOk = True Then Exit Sub
    TxtRedutor.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRedutor = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRedutor = "" Then Exit Sub
    If Opcao = "I" And Mid(TxtRedutor, 6, 1) <> "-" Then
        MascTip = "#####": MascCpo = TxtRedutor: Mascara: TxtRedutor = MascRet + "-0"
        TxtRedutor = MCalcDac(TxtRedutor)
    Else
        MascTip = "#####-#": MascCpo = TxtRedutor: Mascara: TxtRedutor = MascRet
        TxtRedutor = MCalcDac(TxtRedutor)
    End If
    LblNavega
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Redutor = " + MSqlStr(TxtRedutor)
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    If Not (TblContPlano.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtRedutor.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then
           Ler_Tabela
           SQL = " SELECT COUNT(*) FROM ContLancamento" + Chr(13)
           SQL = SQL + " WHERE (Debite = " + MSqlStr(TxtRedutor) + Chr(13)
           SQL = SQL + "        OR" + Chr(13)
           SQL = SQL + "        Credite = " + MSqlStr(TxtRedutor) + Chr(13)
           SQL = SQL + "        )"
           Set TblContLcto = AbreTabela.SqlSELECT(SQL)
           If TblContLcto(0) <> 0 Then
              MsgBox "Existe Lançamentos para esta conta" + Chr(13) + "NÃO PODE SER EXCLUIDA !!!", vbExclamation, "Atenção !!!"
              Set TblContLcto = Nothing
              Limpa_Campos
              TxtRedutor.SetFocus
              Exit Sub
           End If
           Set TblContLcto = Nothing
           Gravar.Enabled = True
           Gravar.SetFocus
           Exit Sub
        End If
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtRedutor.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtConta_GotFocus()
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    If TxtConta.Width = 585 Then
        TxtConta.BackColor = &H80000016
    Else
        TxtConta.BackColor = &H80000005
    End If
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    TxtConta.Width = 585
    If TxtConta <> "" Then
        MascTip = "##": MascCpo = TxtConta: Mascara: TxtConta = MascRet
    End If
    If Val(TxtConta) = 0 Then TxtConta = ""
End Sub
Private Sub TxtConta_DropDown()
    TxtConta.Width = 3000
End Sub
Private Sub TxtConta_Click()
    TxtConta.Width = 585
    TxtConta = Trim(Left(TxtConta, 3))
End Sub
Private Sub TxtPadrao_GotFocus()
    TxtPadrao.SelStart = 0
    TxtPadrao.SelLength = Len(TxtPadrao)
    If TxtPadrao.Width = 585 Then
        TxtPadrao.BackColor = &H80000016
    Else
        TxtPadrao.BackColor = &H80000005
    End If
End Sub
Private Sub TxtPadrao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPadrao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPadrao_LostFocus()
    TxtPadrao.BackColor = &H80000005
    TxtPadrao.Width = 585
    If TxtPadrao <> "" Then
        MascTip = "##": MascCpo = TxtPadrao: Mascara: TxtPadrao = MascRet
    End If
End Sub
Private Sub TxtPadrao_DropDown()
    TxtPadrao.Width = 3000
End Sub
Private Sub TxtPadrao_Click()
    TxtPadrao.Width = 585
    TxtPadrao = Trim(Left(TxtPadrao, 3))
End Sub
Private Sub TabNavegacao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    TxtConta.Width = 585
    TxtConta = Trim(Left(TxtConta, 3))
    TxtPadrao.Width = 585
    TxtPadrao = Trim(Left(TxtPadrao, 3))
    If TxtElementar = "A" Then
        TxtClassificacao.Width = 2000
        If Len(TxtClassificacao) <> 0 Then
            If Len(TxtClassificacao) >= 6 Then
               TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
            End If
        End If
    End If
    DoEvents
End Sub
Private Sub TxtClassificacao_GotFocus()
    MensStatusBar "[F1]-Grid"
    If TxtRedutor <> "" Then
        If TxtElementar = "A" Then
            If Len(TxtClassificacao) <> 0 Then
               If Len(TxtClassificacao) >= 6 Then
                  TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
               End If
            End If
            '****************************************************************************************************************************
            SQL = " SELECT Classificacao,Descricao" + Chr(13)
            SQL = SQL + " FROM   ContPlano " + Chr(13)
            SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND    LENGTH(TRIM(Classificacao)) = 6" + Chr(13)
            SQL = SQL + " GROUP BY Classificacao,Descricao"
            Set TblConsCla = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCla.EOF) Then
               TblConsCla.MoveFirst
               While Not (TblConsCla.EOF)
                    TxtClassificacao.AddItem (TblConsCla("Classificacao") + " " + TblConsCla("Descricao"))
                    TblConsCla.MoveNext
                 Wend
            End If
            Set TblConsCla = Nothing
        Else
            TxtClassificacao = Trim(Left(TxtClassificacao, 6))
        End If
    End If
    TxtClassificacao.SelStart = 0
    TxtClassificacao.SelLength = Len(TxtClassificacao)
    If TxtClassificacao.Width = 2000 Then
        TxtClassificacao.BackColor = &H80000016
    Else
        TxtClassificacao.BackColor = &H80000005
    End If
End Sub
Private Sub TxtClassificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClassificacao = ""
        FocoPoint = True
        Transfer = "FrmContPlano.TxtClassificacao"
        FrmGridContPlanoBasico.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClassificacao_LostFocus()
    MensStatusBar ""
    TxtClassificacao.BackColor = &H80000005
    If TxtClassificacao <> "" Then
        If TxtElementar = "A" Then
            If Len(TxtClassificacao) <> 0 Then
               If Len(TxtClassificacao) >= 6 Then
                  TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
               End If
            End If
        Else
            TxtClassificacao = Trim(Left(TxtClassificacao, 6))
        End If
        TestaClassificacao
    End If
    TxtClassificacao.Width = 2000
End Sub
Private Sub TxtClassificacao_DropDown()
    TxtClassificacao.Width = 5000
End Sub
Private Sub TxtClassificacao_Click()
    TxtClassificacao.Width = 2000
    If Len(TxtClassificacao) <> 0 Then
       TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
    End If
End Sub
Private Sub TestaClassificacao()
    Dim GrauConta As Integer
    Cpo = ""
    For A = 1 To Len(TxtClassificacao)
        If Mid(TxtClassificacao, A, 1) >= "0" And Mid(TxtClassificacao, A, 1) <= "9" Then
            Cpo = Cpo + Mid(TxtClassificacao, A, 1)
        End If
        If Mid(TxtClassificacao, A, 1) = "-" Then
            Cpo = Cpo + Mid(TxtClassificacao, A, 1)
        End If
    Next A
    TxtClassificacao = Cpo
    GrauConta = Len(Trim(TxtClassificacao))
    If Not (GrauConta = 1 Or GrauConta = 2 Or GrauConta = 4 Or GrauConta = 6 Or GrauConta = 13) Then
        MsgBox "             GrauConta INVALIDO !!!  USE OS FORMATOS ..." + Chr(13) + Chr(13) + "X ou X . X ou X . X . XX ou X . X . XX . XX ou X . X . XX . XX . XXXXX - X", vbExclamation, "Atenção !!!"
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    If TxtClassificacao <> "" Then
        If Len(Trim(TxtClassificacao)) > 6 Then
            TxtElementar = "A"
        Else
            TxtElementar = "S"
        End If
    End If
    If Opcao = "A" Then
        If TblContPlanoAux("Classificacao") = TxtClassificacao Then GoTo 50
    End If
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtClassificacao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "JÁ CADASTRADO PARA A CONTA : " + TblCons("Redutor") + Chr(13) + Chr(13) + MCenterSt(TblCons("Descricao"), 50), vbInformation, "Atenção !!!"
        Set TblCons = Nothing
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
50
    If Len(Trim(TxtClassificacao)) = 1 Then Exit Sub
    GrauConta = 1
100
    Conta = Left(TxtClassificacao, GrauConta)
    SQL = "SELECT Redutor  FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + AspTip + Conta + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "FAVOR CADASTRAR A CONTA COM A CLASSIFICAÇÃO : " + Conta, vbInformation, "Atenção !!!"
        Set TblCons = Nothing
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    If GrauConta = 1 Then GrauConta = 2: GoTo 200
    If GrauConta = 2 Then GrauConta = 4: GoTo 200
    If GrauConta = 4 Then GrauConta = 6: GoTo 200
    If GrauConta = 6 Then GrauConta = 13: GoTo 200
200
    If Len(Trim(Left(TxtClassificacao, GrauConta))) = Len(Trim(TxtClassificacao)) Then Exit Sub
    GoTo 100
End Sub
Private Sub CmdClassificacao_Click()
    If TxtRedutor = "" Then Exit Sub
    If Not (Opcao = "I" Or Opcao = "A") Then Exit Sub
    LblDispNivel = "1"
    TxtReferenciaClickOk = True
    CarregaClassificacao
End Sub
Private Sub CmdSobe_Click()
    If LblDispNivel < "4" Then
       LblDispNivel = CStr(LblDispNivel + 1)
    End If
    If LblDispNivel = "4" Then
        CmdDesce.SetFocus
    End If
    CarregaClassificacao
End Sub
Private Sub CmdDesce_Click()
    If LblDispNivel > "1" Then
        LblDispNivel = CStr(LblDispNivel - 1)
    End If
    If LblDispNivel = "1" Then
        CmdSobe.SetFocus
    End If
    CarregaClassificacao
End Sub
Private Sub ListaClassificacao_Click()
    If LblDispNivel >= "1" And LblDispNivel < "4" Then
        CmdSobe.SetFocus
        Exit Sub
    End If
    If LblDispNivelLblDispNivel = "4" Then
        CmdDesce.SetFocus
        Exit Sub
    End If
End Sub
Private Sub ListaClassificacao_DblClick()
    If LblDispNivel < "4" Then
       CmdSobe_Click
    Else
       CmdOk_Click
    End If
End Sub
Private Sub CmdOk_Click()
    '**************************************************************************************************************
    FraClassificacao.Visible = False
    '**************************************************************************************************************
    TxtClassificacao = MLeft(ListaClassificacao.List(ListaClassificacao.ListIndex), "-")
    '**************************************************************************************************************
    TxtClassificacao.SelStart = 0
    TxtClassificacao.SelLength = Len(TxtClassificacao)
    TxtClassificacao.BackColor = &H80000016
    If TxtClassificacao <> "" Then
        If TxtElementar = "A" Then
            If Len(TxtClassificacao) <> 0 Then
               TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
            End If
        Else
            TxtClassificacao = Trim(Left(TxtClassificacao, 6))
        End If
       ' TestaClassificacao
    End If
    TxtClassificacao.Width = 2000
    TxtClassificacao.SetFocus
    TxtReferenciaClickOk = False
End Sub
Private Sub CarregaClassificacao()
    If ListaClassificacao.ListIndex < 0 And LblDispNivel <> "1" Then
       MsgBox "Selecione um Grupo Clicando na Lista", vbInformation, "Atenção !!!"
       Exit Sub
    End If
    '**************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '**************************************************************************************************************
    FraClassificacao.Visible = True
    '**************************************************************************************************************
    Classificacao = MLeft(ListaClassificacao.List(ListaClassificacao.ListIndex), "-")
    '**************************************************************************************************************
    ListaClassificacao.Clear
    If LblDispNivel = "1" Then
        SQL = " SELECT Classificacao,Descricao" + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   LENGTH(Classificacao) = 1" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao"
    End If
    If LblDispNivel = "2" Then
        SQL = " SELECT Classificacao,Descricao" + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   SUBSTR(Classificacao,1,1) = " + MSqlStr(Left(Classificacao, 1)) + Chr(13)
        SQL = SQL + " AND   LENGTH(Classificacao) = 2" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao"
    End If
    If LblDispNivel = "3" Then
        SQL = " SELECT Classificacao,Descricao" + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   SUBSTR(Classificacao,1,2) = " + MSqlStr(Left(Classificacao, 2)) + Chr(13)
        SQL = SQL + " AND   LENGTH(Classificacao) = 4" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao"
    End If
    If LblDispNivel = "4" Then
        SQL = " SELECT Classificacao,Descricao" + Chr(13)
        SQL = SQL + " FROM ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   SUBSTR(Classificacao,1,4) = " + MSqlStr(Left(Classificacao, 4)) + Chr(13)
        SQL = SQL + " AND   LENGTH(Classificacao) = 6" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao"
    End If
    Set TblConsCla = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCla.EOF) Then
       TblConsCla.MoveFirst
       While Not (TblConsCla.EOF)
            ListaClassificacao.AddItem (TblConsCla("Classificacao") + "-" + TblConsCla("Descricao"))
            TblConsCla.MoveNext
         Wend
    End If
    Set TblConsCla = Nothing
    '**************************************************************************************************************
    ListaClassificacao.ListIndex = 0
    ListaClassificacao.TopIndex = 0
    '**************************************************************************************************************
    Screen.MousePointer = 0
    '**************************************************************************************************************
End Sub
Private Sub TxtSped_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSped.SelStart = 0
    TxtSped.SelLength = Len(TxtSped)
    TxtSped.BackColor = &H80000016
End Sub
Private Sub TxtSped_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSped = ""
        FocoPoint = True
        Set Foco = Me.TxtSped
        If TxtConta = "01" Then Transfer = "CONTPLANO:1"
        If TxtConta = "02" Then Transfer = "CONTPLANO:2"
        If TxtConta = "03" Then Transfer = "CONTPLANO:2"
        If TxtConta = "04" Then Transfer = "CONTPLANO:3"
        If TxtConta = "05" Then Transfer = "CONTPLANO:3"
        If TxtConta = "09" Then Transfer = "CONTPLANO:G"
        FrmGridContSpedPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSped_LostFocus()
    MensStatusBar ""
    TxtSped.BackColor = &H80000005
    If TxtSped <> "" Then
        TestaSped
        DescricaoSped
    End If
End Sub
Private Sub DescricaoSped()
   '***********************************************************************************************
    If TxtSped = "" Then Exit Sub
    SQL = "SELECT * FROM ContSpedPlano WHERE Classificacao = " + MSqlStr(TxtSped)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblSped.Caption = MNull(TblCons("Descricao"))
        If Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2" Then
            If Left(TxtClassificacao, 1) <> Left(TxtSped, 1) Then
               MsgBox "Conta Referencial Diferente da Classificação Contabil", vbExclamation, "Atenção !!!"
            End If
        End If
    Else
        LblSped.Caption = ""
        If TxtSped <> "" Then
            MsgBox "Sped Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtSped = ""
        End If
    End If
    Set TblCons = Nothing
    '***********************************************************************************************
End Sub
Private Sub TestaSped()
    If Opcao = "A" Then
        If TblContPlanoAux("Sped") = TxtSped Then Exit Sub
    End If
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Sped = " + AspTip + TxtSped + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "JÁ CADASTRADO PARA A CONTA : " + TblCons("Redutor") + Chr(13) + Chr(13) + MCenterSt(TblCons("Descricao"), 50), vbInformation, "Atenção !!!"
        Set TblCons = Nothing
       'TxtSped.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSpedEcf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSpedEcf.SelStart = 0
    TxtSpedEcf.SelLength = Len(TxtSpedEcf)
    TxtSpedEcf.BackColor = &H80000016
End Sub
Private Sub TxtSpedEcf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSpedEcf = ""
        FocoPoint = True
        Set Foco = Me.TxtSpedEcf
        If TxtConta = "01" Then Transfer = "CONTPLANO:1"
        If TxtConta = "02" Then Transfer = "CONTPLANO:2"
        If TxtConta = "03" Then Transfer = "CONTPLANO:2"
        If TxtConta = "04" Then Transfer = "CONTPLANO:3"
        If TxtConta = "05" Then Transfer = "CONTPLANO:3"
        If TxtConta = "09" Then Transfer = "CONTPLANO:G"
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpedEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSpedEcf_LostFocus()
    MensStatusBar ""
    TxtSpedEcf.BackColor = &H80000005
    If TxtSpedEcf <> "" Then
        TestaSpedEcf
        DescricaoSpedEcf
    End If
End Sub
Private Sub DescricaoSpedEcf()
    If TxtSpedEcf = "" Then Exit Sub
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtSpedEcf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblSpedEcf.Caption = MNull(TblCons("Descricao"))
        If TxtConta <> TblCons("Natureza") Then
            If TxtSpedEcf <> "" Then
                MsgBox "Conta/Natureza diferente do Plano de Contas Referencial (" + TblCons("Natureza") + ")", vbExclamation, "Atenção !!!"
            End If
        End If
        If Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2" Then
            If Left(TxtClassificacao, 1) <> Left(TxtSpedEcf, 1) Then
               MsgBox "Conta Referencial Diferente da Classificação Contabil", vbExclamation, "Atenção !!!"
            End If
        End If
    Else
        LblSpedEcf.Caption = ""
        If TxtSpedEcf <> "" Then
            MsgBox "SpedEcf Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtSpedEcf = ""
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TestaSpedEcf()
    If Opcao = "A" Then
        If TblContPlanoAux("SpedEcf") = TxtSpedEcf Then Exit Sub
    End If
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND SpedEcf = " + AspTip + TxtSpedEcf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "JÁ CADASTRADO PARA A CONTA : " + TblCons("Redutor") + Chr(13) + Chr(13) + MCenterSt(TblCons("Descricao"), 50), vbInformation, "Atenção !!!"
        Set TblCons = Nothing
        TxtContabilidade.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdCsv_Click()
    If Not (ArquivExiste("F:\SPED.TXT")) Then
       MsgBox "Arquivo Sped Formato CSV Não Existe", vbExclamation, "Atenção !!!"
       Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    Open "F:\SPED.TXT" For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Classificacao = MOcor_Busca(WW, 1, ";")
        Descricao = Left(UCase(MOcor_Busca(WW, 2, ";")), 80)
        
        Me.Caption = Classificacao + " " + Descricao: DoEvents
        
        Inicial = Trim(MOcor_Busca(WW, 3, ";"))
        Inicial = Left(Inicial, 2) + "/" + Mid(Inicial, 3, 2) + "/" + Right(Inicial, 4)
        Inicial = Replace(Inicial, "//", "")
        
        Final = Trim(MOcor_Busca(WW, 4, ";"))
        Final = Left(Final, 2) + "/" + Mid(Final, 3, 2) + "/" + Right(Final, 4)
        Final = Replace(Final, "//", "")
        
        If Classificacao <> "" And Descricao <> "" Then
            SQL = "SELECT Classificacao FROM ContSpedPlano WHERE Classificacao = " + MSqlStr(Classificacao)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                SQL = "INSERT INTO ContSpedPlano (Classificacao,Descricao,Inicial,Final) VALUES ("
                SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)
                SQL = SQL + MSqlStr(Descricao) + "," + Chr(13)
                SQL = SQL + MSqlDat(Inicial) + "," + Chr(13)
                SQL = SQL + MSqlDat(Final) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
    Wend
    Close
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub TxtContabilidade_GotFocus()
    TxtContabilidade.SelStart = 0
    TxtContabilidade.SelLength = Len(TxtContabilidade)
    TxtContabilidade.BackColor = &H80000016
End Sub
Private Sub TxtContabilidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdOkEfetivar.SetFocus
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc(" ") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0:  CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilidade_LostFocus()
    TxtContabilidade.BackColor = &H80000005
    If TxtContabilidade <> "" Then
        TestaContabilidade
    End If
End Sub
Private Sub TestaContabilidade()
    If Opcao = "A" Then
        If TblContPlanoAux("Contabilidade") = TxtContabilidade Then Exit Sub
    End If
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Contabilidade = " + AspTip + TxtContabilidade + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "JÁ CADASTRADO PARA A CONTA : " + TblCons("Redutor") + Chr(13) + Chr(13) + MCenterSt(TblCons("Descricao"), 50), vbInformation, "Atenção !!!"
        Set TblCons = Nothing
        TxtContabilidade.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
    TxtDescricao = MTrimDos(TxtDescricao)
    LblNavega
End Sub
Private Sub TxtElementar_GotFocus()
    TxtElementar.SelStart = 0
    TxtElementar.SelLength = Len(TxtElementar)
    TxtElementar.BackColor = &H80000016
End Sub
Private Sub TxtElementar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtElementar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtElementar_LostFocus()
    TxtElementar.BackColor = &H80000005
    If TxtElementar <> "" Then
        If Not (TxtElementar = "S" Or TxtElementar = "A") Then
            TxtElementar.SetFocus
        End If
    End If
    LblNavega
End Sub
Private Sub TxtIndSit_GotFocus()
    TxtIndSit.SelStart = 0
    TxtIndSit.SelLength = Len(TxtIndSit)
    TxtIndSit.BackColor = &H80000016
End Sub
Private Sub TxtIndSit_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then:   CmdOkEfetivar.SetFocus: Exit Sub
End Sub
Private Sub TxtIndSit_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    On Error Resume Next
    If KeyAscii = 13 Then
        KeyAscii = 0
        If CmdOkEfetivar.Visible = True Then
            CmdOkEfetivar.SetFocus
            Exit Sub
        Else
            Botao_Gravar
        End If
    End If
End Sub
Private Sub TxtIndSit_LostFocus()
    TxtIndSit.BackColor = &H80000005
    If Not (Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2") Then
        If Not (TxtIndSit = "" Or TxtIndSit = "D" Or TxtIndSit = "R" Or TxtIndSit = "P" Or TxtIndSit = "N") Then
            On Error Resume Next
            TxtIndSit.SetFocus
            Exit Sub
        End If
    Else
        TxtIndSit = ""
    End If
End Sub
Private Sub TxtNivel_GotFocus()
    TxtNivel.SelStart = 0
    TxtNivel.SelLength = Len(TxtNivel)
    TxtNivel.BackColor = &H80000016
End Sub
Private Sub TxtNivel_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNivel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNivel_LostFocus()
    TxtNivel.BackColor = &H80000005
    If Len(TxtNivel) <> 0 Then
        MascTip = "###": MascCpo = TxtNivel: Mascara: TxtNivel = MascRet
    End If
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCnpjCpf.BackColor = &H80000005
    If Len(TxtCnpjCpf) <> 0 Then
        MascTip = "###############: MascCpo = TxtCnpjCpf: Mascara: TxtCnpjCpf = MascRet"
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
    Else
        TxtCnpjCpf = ""
    End If
End Sub
Private Sub TxtLalur_Change()
    If Not (TxtLalur = "A" Or TxtLalur = "E" Or TxtLalur = "P" Or TxtLalur = "L" Or TxtLalur = "") Then
         TxtLalur = ""
    End If
End Sub
Private Sub TxtLalur_GotFocus()
    TxtLalur.SelStart = 0
    TxtLalur.SelLength = Len(TxtLalur)
    TxtLalur.BackColor = &H80000016
End Sub
Private Sub TxtLalur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLalur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLalur_LostFocus()
    TxtLalur.BackColor = &H80000005
    If Len(TxtClassificacao) <> 13 And TxtLalur <> "" Then
       MsgBox "Somente para contas de Analítica", vbExclamation, "Atenção"
       TxtLalur = ""
    End If
    If Not (TxtLalur = "A" Or TxtLalur = "E" Or TxtLalur = "P" Or TxtLalur = "L" Or TxtLalur = "") Then
        TxtLalur.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtLalurB_DblClick()
    If Trim(TxtLalurB) = "" Then TxtLalurB = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLalurB) = "X" Then TxtLalurB = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLalurB_GotFocus()
    TxtLalurB.SelStart = 0
    TxtLalurB.SelLength = Len(TxtLalurB)
    TxtLalurB.BackColor = &H80000016
End Sub
Private Sub TxtLalurB_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLalurB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLalurB_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLalurB_LostFocus()
    TxtLalurB.BackColor = &H80000005
    If Len(TxtClassificacao) <> 13 And TxtLalurB <> "" Then
       MsgBox "Somente para contas de Analítica", vbExclamation, "Atenção"
       TxtLalurB = ""
    End If
End Sub
Private Sub TxtLacs_Change()
    If Not (TxtLacs = "A" Or TxtLacs = "E" Or TxtLacs = "P" Or TxtLacs = "L" Or TxtLacs = "") Then
         TxtLacs = ""
    End If
End Sub
Private Sub TxtLacs_GotFocus()
    TxtLacs.SelStart = 0
    TxtLacs.SelLength = Len(TxtLacs)
    TxtLacs.BackColor = &H80000016
End Sub
Private Sub TxtLacs_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLacs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLacs_LostFocus()
    TxtLacs.BackColor = &H80000005
    If Len(TxtClassificacao) <> 13 And TxtLacs <> "" Then
       MsgBox "Somente para contas de Analítica", vbExclamation, "Atenção"
       TxtLacs = ""
    End If
    If Not (TxtLacs = "A" Or TxtLacs = "E" Or TxtLacs = "P" Or TxtLacs = "L" Or TxtLacs = "") Then
        TxtLacs.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtLacsB_DblClick()
    If Trim(TxtLacsB) = "" Then TxtLacsB = "X": Sendkeys "{TAB}": Exit Sub
    If Trim(TxtLacsB) = "X" Then TxtLacsB = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLacsB_GotFocus()
    TxtLacsB.SelStart = 0
    TxtLacsB.SelLength = Len(TxtLacsB)
    TxtLacsB.BackColor = &H80000016
End Sub
Private Sub TxtLacsB_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLacsB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLacsB_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLacsB_LostFocus()
    TxtLacsB.BackColor = &H80000005
    If Len(TxtClassificacao) <> 13 And TxtLacsB <> "" Then
       MsgBox "Somente para contas de Analítica", vbExclamation, "Atenção"
       TxtLacsB = ""
    End If
End Sub
Private Sub TxtCtaDinamica_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamica.SelStart = 0
    TxtCtaDinamica.SelLength = Len(TxtCtaDinamica)
    TxtCtaDinamica.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamica_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamica = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamica
        FrmGridContSpedTabDinamica.Show
        If TxtCtaDinamica = "" Then LblCtaDinamicaDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamica_LostFocus()
    TxtCtaDinamica.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamica) <> 0 Then
        MascTip = "##": MascCpo = TxtCtaDinamica: Mascara: TxtCtaDinamica = MascRet
        DescricaoCtaDinamica
    Else
        LblCtaDinamicaDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamica()
    If TxtCtaDinamica = "" Then LblCtaDinamicaDescricao.Caption = "": Exit Sub
    If TxtCtaDinamica = "00" Then LblCtaDinamicaDescricao.Caption = "NÃO DEFINIDO": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamica WHERE Codigo = " + MSqlStr(TxtCtaDinamica)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaDescricao.Caption = TblConsTabDin("Descricao")
    Else
        LblCtaDinamicaDescricao.Caption = ""
        If TxtCtaDinamica <> "" Then
            MsgBox "CtaDinamica Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamica.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaIR_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaIR.SelStart = 0
    TxtCtaDinamicaIR.SelLength = Len(TxtCtaDinamicaIR)
    TxtCtaDinamicaIR.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaIR_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaIR = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaIR
        FrmGridContSpedTabDinamicaIR.Show
        If TxtCtaDinamicaIR = "" Then LblCtaDinamicaIRDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaIR_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaIR_LostFocus()
    TxtCtaDinamicaIR.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaIR) <> 0 Then
        DescricaoCtaDinamicaIR
    Else
        LblCtaDinamicaIRDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaIR()
    If TxtCtaDinamicaIR = "" Then LblCtaDinamicaIRDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaIR WHERE Codigo = " + MSqlStr(TxtCtaDinamicaIR)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaIRDescricao.Caption = TblConsTabDin("Descricao")
        SQL = "SELECT Classificacao,Descricao FROM ContPlano WHERE Empresa = '01' AND CtaDinamicaIR = " + MSqlStr(TxtCtaDinamicaIR) + " AND Classificacao <> " + MSqlStr(TxtClassificacao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           MsgBox "Já existe este código para a Conta " + TblCons("Classificacao") + Chr(13) + TblCons("Descricao"), vbExclamation, "Atenção"
        End If
        Set TblCons = Nothing
    Else
        LblCtaDinamicaIRDescricao.Caption = ""
        If TxtCtaDinamicaIR <> "" Then
            MsgBox "CtaDinamicaIR Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaIR.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaPJ_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaPJ.SelStart = 0
    TxtCtaDinamicaPJ.SelLength = Len(TxtCtaDinamicaPJ)
    TxtCtaDinamicaPJ.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaPJ_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaPJ = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaPJ
        FrmGridContSpedTabDinamicaPJ.Show
        If TxtCtaDinamicaPJ = "" Then LblCtaDinamicaPJDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaPJ_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaPJ_LostFocus()
    TxtCtaDinamicaPJ.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaPJ) <> 0 Then
        DescricaoCtaDinamicaPJ
    Else
        LblCtaDinamicaPJDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaPJ()
    If TxtCtaDinamicaPJ = "" Then LblCtaDinamicaPJDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaPJ WHERE Codigo = " + MSqlStr(TxtCtaDinamicaPJ)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaPJDescricao.Caption = TblConsTabDin("Descricao")
        SQL = "SELECT Classificacao,Descricao FROM ContPlano WHERE Empresa = '01' AND CtaDinamicaPJ = " + MSqlStr(TxtCtaDinamicaPJ) + " AND Classificacao <> " + MSqlStr(TxtClassificacao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           MsgBox "Já existe este código para a Conta " + TblCons("Classificacao") + Chr(13) + TblCons("Descricao"), vbExclamation, "Atenção"
        End If
        Set TblCons = Nothing
    Else
        LblCtaDinamicaPJDescricao.Caption = ""
        If TxtCtaDinamicaPJ <> "" Then
            MsgBox "CtaDinamicaPJ Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaPJ.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaPres_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaPres.SelStart = 0
    TxtCtaDinamicaPres.SelLength = Len(TxtCtaDinamicaPres)
    TxtCtaDinamicaPres.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaPres_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaPres = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaPres
        FrmGridContSpedTabDinamicaPres.Show
        If TxtCtaDinamicaPres = "" Then LblCtaDinamicaPresDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaPres_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaPres_LostFocus()
    TxtCtaDinamicaPres.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaPres) <> 0 Then
        DescricaoCtaDinamicaPres
    Else
        LblCtaDinamicaPresDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaPres()
    If TxtCtaDinamicaPres = "" Then LblCtaDinamicaPresDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaPres WHERE Codigo = " + MSqlStr(TxtCtaDinamicaPres)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaPresDescricao.Caption = TblConsTabDin("Descricao")
    Else
        LblCtaDinamicaPresDescricao.Caption = ""
        If TxtCtaDinamicaPres <> "" Then
            MsgBox "CtaDinamicaPres Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaPres.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaPrIr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaPrIr.SelStart = 0
    TxtCtaDinamicaPrIr.SelLength = Len(TxtCtaDinamicaPrIr)
    TxtCtaDinamicaPrIr.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaPrIr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaPrIr = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaPrIr
        FrmGridContSpedTabDinamicaPrIr.Show
        If TxtCtaDinamicaPrIr = "" Then LblCtaDinamicaPrIrDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaPrIr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaPrIr_LostFocus()
    TxtCtaDinamicaPrIr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaPrIr) <> 0 Then
        DescricaoCtaDinamicaPrIr
    Else
        LblCtaDinamicaPrIrDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaPrIr()
    If TxtCtaDinamicaPrIr = "" Then LblCtaDinamicaPrIrDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaPrIr WHERE Codigo = " + MSqlStr(TxtCtaDinamicaPrIr)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaPrIrDescricao.Caption = TblConsTabDin("Descricao")
    Else
        LblCtaDinamicaPrIrDescricao.Caption = ""
        If TxtCtaDinamicaPrIr <> "" Then
            MsgBox "CtaDinamicaPrIr Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaPrIr.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaPrCs_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaPrCs.SelStart = 0
    TxtCtaDinamicaPrCs.SelLength = Len(TxtCtaDinamicaPrCs)
    TxtCtaDinamicaPrCs.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaPrCs_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaPrCs = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaPrCs
        FrmGridContSpedTabDinamicaPrCs.Show
        If TxtCtaDinamicaPrCs = "" Then LblCtaDinamicaPrCsDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaPrCs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaPrCs_LostFocus()
    TxtCtaDinamicaPrCs.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaPrCs) <> 0 Then
        DescricaoCtaDinamicaPrCs
    Else
        LblCtaDinamicaPrCsDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaPrCs()
    If TxtCtaDinamicaPrCs = "" Then LblCtaDinamicaPrCsDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaPrCs WHERE Codigo = " + MSqlStr(TxtCtaDinamicaPrCs)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaPrCsDescricao.Caption = TblConsTabDin("Descricao")
    Else
        LblCtaDinamicaPrCsDescricao.Caption = ""
        If TxtCtaDinamicaPrCs <> "" Then
            MsgBox "CtaDinamicaPrCs Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaPrCs.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtCtaDinamicaPrCsll_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCtaDinamicaPrCsll.SelStart = 0
    TxtCtaDinamicaPrCsll.SelLength = Len(TxtCtaDinamicaPrCsll)
    TxtCtaDinamicaPrCsll.BackColor = &H80000016
End Sub
Private Sub TxtCtaDinamicaPrCsll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCtaDinamicaPrCsll = ""
        FocoPoint = True
        Set Foco = Me.TxtCtaDinamicaPrCsll
        FrmGridContSpedTabDinamicaPrCsll.Show
        If TxtCtaDinamicaPrCsll = "" Then LblCtaDinamicaPrCsllDescricao.Caption = "": Exit Sub
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaDinamicaPrCsll_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaDinamicaPrCsll_LostFocus()
    TxtCtaDinamicaPrCsll.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCtaDinamicaPrCsll) <> 0 Then
        DescricaoCtaDinamicaPrCsll
    Else
        LblCtaDinamicaPrCsllDescricao = ""
    End If
End Sub
Private Sub DescricaoCtaDinamicaPrCsll()
    If TxtCtaDinamicaPrCsll = "" Then LblCtaDinamicaPrCsllDescricao.Caption = "": Exit Sub
    SQL = "SELECT Descricao FROM ContSpedTabDinamicaPrCsll WHERE Codigo = " + MSqlStr(TxtCtaDinamicaPrCsll)
    Set TblConsTabDin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTabDin.EOF) Then
        LblCtaDinamicaPrCsllDescricao.Caption = TblConsTabDin("Descricao")
    Else
        LblCtaDinamicaPrCsllDescricao.Caption = ""
        If TxtCtaDinamicaPrCsll <> "" Then
            MsgBox "CtaDinamicaPrCsll Não Cadastrado", vbExclamation, "Atenção"
            TxtCtaDinamicaPrCsll.SetFocus
        End If
    End If
    Set TblConsTabDin = Nothing
End Sub
Private Sub TxtUMovimento_GotFocus()
    If Opcao = "I" And (TxtUMovimento = "" Or Val(TxtUMovimento) = 0) Then
        TxtUMovimento = CStr(TblWorkEmp("Data"))
    End If
    TxtUMovimento.SelStart = 0
    TxtUMovimento.SelLength = Len(TxtUMovimento)
    TxtUMovimento.BackColor = &H80000016
End Sub
Private Sub TxtUMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUMovimento_LostFocus()
    TxtUMovimento.BackColor = &H80000005
    If Len(TxtUMovimento) <> 0 Then
        Set Foco = Me.TxtUMovimento
        MascTip = "##/##/####": MascCpo = TxtUMovimento: Mascara: TxtUMovimento = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** Saldo ************************************************************************
'*********************************************************************************************************************************
Private Sub DisplaySaldo()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.MesAno As " + DBGridSaldo.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.SaldoInicial As " + DBGridSaldo.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.Debito As " + DBGridSaldo.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.Credito As " + DBGridSaldo.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.SaldoFinal As " + DBGridSaldo.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp"
    SQL = SQL + " ORDER BY SUBSTR(ContPlanoSaldoTmp.MesAno,3,2),SUBSTR(ContPlanoSaldoTmp.MesAno,1,2)"
    On Error Resume Next
    TblGridContPlanoSaldo.Close
    On Error GoTo 0
    TblGridContPlanoSaldo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldo.DataSource = TblGridContPlanoSaldo
    If Not (TblGridContPlanoSaldo.EOF) Then TblGridContPlanoSaldo.MoveLast
End Sub
Private Sub CmdSaldoFirst_Click()
    If Not (TblGridContPlanoSaldo.EOF) Then TblGridContPlanoSaldo.MoveFirst
    CmdSaldoFirst.SetFocus
End Sub
Private Sub CmdSaldoPrevious_Click()
    If Not TblGridContPlanoSaldo.BOF Then TblGridContPlanoSaldo.MovePrevious
    On Error Resume Next
    If DBGridSaldo.Row < 0 Then TblGridContPlanoSaldo.MoveFirst
    On Error GoTo 0
    CmdSaldoPrevious.SetFocus
End Sub
Private Sub CmdSaldoNext_Click()
    If Not TblGridContPlanoSaldo.EOF Then TblGridContPlanoSaldo.MoveNext
    On Error Resume Next
    If DBGridSaldo.Row < 0 Then TblGridContPlanoSaldo.MoveLast
    On Error GoTo 0
    CmdSaldoNext.SetFocus
End Sub
Private Sub CmdSaldoLast_Click()
    If Not (TblGridContPlanoSaldo.EOF) Then TblGridContPlanoSaldo.MoveLast
    CmdSaldoLast.SetFocus
End Sub
'***********************************************************
Private Sub CmdImprimirSaldo_Click()
    Arq = PastaLinner + "Video"
    Open Arq For Output As #1
    Print #1, String(95, "=")
    Print #1, MCenterSt(TblWorkEmp("Empresa") + "-" + TblWorkEmp("Fantasia"), 95)
    Print #1, String(95, "=")
    Print #1, MCenterSt(MSpaceSt(TxtClassificacao + " " + TxtDescricao, 1), 95)
    Print #1, String(95, "=")
    Print #1,
    Print #1, "MÊS/ANO         SALDO INICIAL               DEBITOS              CRÉDITOS           SALDO FINAL"
    '***********************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContPlanoSaldoTmp.MesAno , " + Chr(13)
    SQL = SQL + " CASE WHEN ContPlanoSaldoTmp.SaldoInicial < 0 THEN " + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoTmp.SaldoInicial),'FM999g999g999g999d00')||' D'" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoTmp.SaldoInicial),'FM999g999g999g999d00')||' C'" + Chr(13)
    SQL = SQL + "      END , " + Chr(13)
    SQL = SQL + " TO_CHAR(ContPlanoSaldoTmp.Debito,'FM999g999g999g999d00') , " + Chr(13)
    SQL = SQL + " TO_CHAR(ContPlanoSaldoTmp.Credito ,'FM999g999g999g999d00') , " + Chr(13)
    SQL = SQL + " CASE WHEN ContPlanoSaldoTmp.SaldoFinal < 0 THEN " + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoTmp.SaldoFinal),'FM999g999g999g999d00')||' D'" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoTmp.SaldoFinal),'FM999g999g999g999d00')||' C'" + Chr(13)
    SQL = SQL + "      END" + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoTmp"
    SQL = SQL + " ORDER BY SUBSTR(ContPlanoSaldoTmp.MesAno,3,2),SUBSTR(ContPlanoSaldoTmp.MesAno,1,2)"
    '***********************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       AC = ""
       While Not (TblCons.EOF)
           If AC <> Right(TblCons(0), 2) Then
              Print #1, String(95, "-")
              AC = Right(TblCons(0), 2)
           End If
           Print #1, Left(TblCons(0), 2) + "/20" + Right(TblCons(0), 2);
           Print #1, MRightSt(TblCons(1), 22);
           Print #1, MRightSt(TblCons(2), 22);
           Print #1, MRightSt(TblCons(3), 22);
           Print #1, MRightSt(TblCons(4), 22)
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    Print #1, String(95, "=")
    Close 1
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
    Set Chamada = Nothing
End Sub
'***********************************************************
'******************* SaldoCC *******************************
'***********************************************************
Private Sub DisplaySaldoCC()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.CCusto As " + DBGridSaldoCC.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome As " + DBGridSaldoCC.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.MesAno As " + DBGridSaldoCC.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.SaldoInicial As " + DBGridSaldoCC.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.Debito As " + DBGridSaldoCC.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.Credito As " + DBGridSaldoCC.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.SaldoFinal As " + DBGridSaldoCC.Columns(6).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadCCusto" + " ," + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadCCusto.Codigo = ContPlanoSaldoCCTmp.CCusto " + Chr(13)
    SQL = SQL + " ORDER BY ContPlanoSaldoCCTmp.CCusto,SUBSTR(ContPlanoSaldoCCTmp.MesAno,3,2),SUBSTR(ContPlanoSaldoCCTmp.MesAno,1,2)"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridContPlanoSaldoCC.Close
    On Error GoTo 0
    TblGridContPlanoSaldoCC.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldoCC.DataSource = TblGridContPlanoSaldoCC
    If Not (TblGridContPlanoSaldoCC.EOF) Then TblGridContPlanoSaldoCC.MoveLast
End Sub
Private Sub CmdSaldoCCFirst_Click()
    If Not (TblGridContPlanoSaldoCC.EOF) Then TblGridContPlanoSaldoCC.MoveFirst
    CmdSaldoCCFirst.SetFocus
End Sub
Private Sub CmdSaldoCCPrevious_Click()
    If Not TblGridContPlanoSaldoCC.BOF Then TblGridContPlanoSaldoCC.MovePrevious
    On Error Resume Next
    If DBGridSaldoCC.Row < 0 Then TblGridContPlanoSaldoCC.MoveFirst
    On Error GoTo 0
    CmdSaldoCCPrevious.SetFocus
End Sub
Private Sub CmdSaldoCCNext_Click()
    If Not TblGridContPlanoSaldoCC.EOF Then TblGridContPlanoSaldoCC.MoveNext
    On Error Resume Next
    If DBGridSaldoCC.Row < 0 Then TblGridContPlanoSaldoCC.MoveLast
    On Error GoTo 0
    CmdSaldoCCNext.SetFocus
End Sub
Private Sub CmdSaldoCCLast_Click()
    If Not (TblGridContPlanoSaldoCC.EOF) Then TblGridContPlanoSaldoCC.MoveLast
    CmdSaldoCCLast.SetFocus
End Sub
Private Sub CmdImprimirSaldoCC_Click()
    Arq = PastaLinner + "Video"
    Open Arq For Output As #1
    Print #1, String(120, "=")
    Print #1, MCenterSt(TblWorkEmp("Empresa") + "-" + TblWorkEmp("Fantasia"), 120)
    Print #1, String(120, "=")
    Print #1, MCenterSt(MSpaceSt(TxtClassificacao + " " + TxtDescricao, 1), 120)
    Print #1, String(120, "=")
    Print #1,
    Print #1, "CENTRO DE CUSTO          MÊS/ANO         SALDO INICIAL               DEBITOS              CRÉDITOS           SALDO FINAL"
    Print #1, String(120, "-")
    '***********************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.CCusto , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome , " + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp.MesAno , " + Chr(13)
    SQL = SQL + " CASE WHEN ContPlanoSaldoCCTmp.SaldoInicial < 0 THEN " + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoCCTmp.SaldoInicial),'FM999g999g999g999d00')||' D'" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoCCTmp.SaldoInicial),'FM999g999g999g999d00')||' C'" + Chr(13)
    SQL = SQL + "      END , " + Chr(13)
    SQL = SQL + " TO_CHAR(ContPlanoSaldoCCTmp.Debito,'FM999g999g999g999d00') , " + Chr(13)
    SQL = SQL + " TO_CHAR(ContPlanoSaldoCCTmp.Credito ,'FM999g999g999g999d00') , " + Chr(13)
    SQL = SQL + " CASE WHEN ContPlanoSaldoCCTmp.SaldoFinal < 0 THEN " + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoCCTmp.SaldoFinal),'FM999g999g999g999d00')||' D'" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "           TO_CHAR(ABS(ContPlanoSaldoCCTmp.SaldoFinal),'FM999g999g999g999d00')||' C'" + Chr(13)
    SQL = SQL + "      END" + Chr(13)
    SQL = SQL + " FROM CadCCusto" + " ," + Chr(13)
    SQL = SQL + " ContPlanoSaldoCCTmp" + Chr(13)
    SQL = SQL + " WHERE CadCCusto.Codigo = ContPlanoSaldoCCTmp.CCusto " + Chr(13)
    SQL = SQL + " ORDER BY ContPlanoSaldoCCTmp.CCusto,SUBSTR(ContPlanoSaldoCCTmp.MesAno,3,2),SUBSTR(ContPlanoSaldoCCTmp.MesAno,1,2)"
    '***********************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       AC = TblCons(0): ACC = Right(TblCons(2), 2)
       While Not (TblCons.EOF)
           If ACC <> Right(TblCons(2), 2) Then
              Print #1, String(120, "*")
              ACC = Right(TblCons(2), 2)
           End If
           If AC <> TblCons(0) Then
              Print #1, String(120, "*")
              Print #1, String(120, "*")
              AC = TblCons(0)
           End If
           Print #1, TblCons(0); "-";
           Print #1, MLeftSt(TblCons(1), 19);
           Print #1, Left(TblCons(2), 2) + "/20" + Right(TblCons(2), 2);
           Print #1, MRightSt(TblCons(3), 22);
           Print #1, MRightSt(TblCons(4), 22);
           Print #1, MRightSt(TblCons(5), 22);
           Print #1, MRightSt(TblCons(6), 22)
           TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    Print #1, String(120, "=")
    Close 1
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
    Set Chamada = Nothing
End Sub
Private Sub AjustarPlano()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " INSERT INTO ContPlano(" + Chr(13)
    SQL = SQL + " Redutor," + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Elementar," + Chr(13)
    SQL = SQL + " Nivel," + Chr(13)
    SQL = SQL + " UMovimento," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " GrupoGeral," + Chr(13)
    SQL = SQL + " Sped," + Chr(13)
    SQL = SQL + " Contabilidade," + Chr(13)
    SQL = SQL + " IndsIt," + Chr(13)
    SQL = SQL + " Conta," + Chr(13)
    SQL = SQL + " CnpjCpf," + Chr(13)
    SQL = SQL + " Lalur," + Chr(13)
    SQL = SQL + " Lalurb," + Chr(13)
    SQL = SQL + " Padrao," + Chr(13)
    SQL = SQL + " SpedEcf," + Chr(13)
    SQL = SQL + " CtaDinamica," + Chr(13)
    SQL = SQL + " Lacs," + Chr(13)
    SQL = SQL + " Lacsb," + Chr(13)
    SQL = SQL + " CtaDinamicaIr," + Chr(13)
    SQL = SQL + " CtaDinamicaPJ," + Chr(13)
    SQL = SQL + " CtaDinamicaPRcs," + Chr(13)
    SQL = SQL + " CtaDinamicaPRcsll," + Chr(13)
    SQL = SQL + " CtaDinamicaPRes," + Chr(13)
    SQL = SQL + " CtaDinamicaPRir)" + Chr(13)
    SQL = SQL + "  SELECT" + Chr(13)
    SQL = SQL + "  Redutor            AS           Redutor," + Chr(13)
    SQL = SQL + "  Max(Classificacao)AS           Classificacao," + Chr(13)
    SQL = SQL + "  Max(Descricao)AS               Descricao," + Chr(13)
    SQL = SQL + "  Max(Elementar)AS               Elementar," + Chr(13)
    SQL = SQL + "  Max(Nivel)AS                   Nivel," + Chr(13)
    SQL = SQL + "  Max(UMovimento)AS              UMovimento," + Chr(13)
    SQL = SQL + "  '01'         AS                 Empresa," + Chr(13)
    SQL = SQL + "  Max(Grupo)AS                   Grupo," + Chr(13)
    SQL = SQL + "  Max(GrupoGeral)AS              GrupoGeral," + Chr(13)
    SQL = SQL + "  Max(Sped)AS                    Sped," + Chr(13)
    SQL = SQL + "  Max(Contabilidade)AS           Contabilidade," + Chr(13)
    SQL = SQL + "  Max(IndSit)AS                  IndSit," + Chr(13)
    SQL = SQL + "  Max(Conta)AS                   Conta," + Chr(13)
    SQL = SQL + "  Max(CnpjCpf)AS                 CnpjCpf," + Chr(13)
    SQL = SQL + "  Max(Lalur)AS                   Lalur," + Chr(13)
    SQL = SQL + "  Max(Lalurb)AS                  Lalurb," + Chr(13)
    SQL = SQL + "  Max(Padrao)AS                  Padrao," + Chr(13)
    SQL = SQL + "  Max(SpedEcf)AS                 SpedEcf," + Chr(13)
    SQL = SQL + "  Max(CtaDinamica)AS             CtaDinamica," + Chr(13)
    SQL = SQL + "  Max(LACS)AS                    LACS," + Chr(13)
    SQL = SQL + "  Max(LACSb)AS                   LACSb," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaIr)AS           CtaDinamicaIr," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaPJ)AS           CtaDinamicaPJ," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaPRcs)AS         CtaDinamicaPRcs," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaPRcsll)AS       CtaDinamicaPRcsll," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaPRes)AS         CtaDinamicaPRes," + Chr(13)
    SQL = SQL + "  Max(CtaDinamicaPRir)AS         CtaDinamicaPRir" + Chr(13)
    SQL = SQL + "  FROM   ContPlano" + Chr(13)
    SQL = SQL + "  WHERE  Empresa<>'01'" + Chr(13)
    SQL = SQL + "  AND    Redutor NOT IN (SELECT Redutor FROM   ContPlano WHERE  Empresa='01')" + Chr(13)
    SQL = SQL + "  GROUP BY Redutor" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE ContPlano SET" + Chr(13)
    SQL = SQL + "  Classificacao=Grupo||Redutor" + Chr(13)
    SQL = SQL + "  WHERE  Elementar='E'" + Chr(13)
    SQL = SQL + "  AND    Classificacao<>Grupo||Redutor" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Associacao AS Empresa" + Chr(13)
    SQL = SQL + " FROM   CadEmpresaGrupo" + Chr(13)
    SQL = SQL + " WHERE  Sistema='CONTABILIDADE'" + Chr(13)
    SQL = SQL + " AND    Associacao<>'01'" + Chr(13)
    SQL = SQL + " ORDER BY Associacao " + Chr(13)
    '****************************************************************************************************************************
    Set TblConsEmpBase = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsEmpBase.EOF) Then
        TblConsEmpBase.MoveFirst
        While Not (TblConsEmpBase.EOF)
            '********************************************************************************************************************
            EmpBase = TblConsEmpBase("Empresa")
            '********************************************************************************************************************
            SQL = " INSERT INTO ContPlano(" + Chr(13)
            SQL = SQL + " Redutor," + Chr(13)
            SQL = SQL + " Classificacao," + Chr(13)
            SQL = SQL + " Descricao," + Chr(13)
            SQL = SQL + " Elementar," + Chr(13)
            SQL = SQL + " Nivel," + Chr(13)
            SQL = SQL + " UMovimento," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Grupo," + Chr(13)
            SQL = SQL + " GrupoGeral," + Chr(13)
            SQL = SQL + " Sped," + Chr(13)
            SQL = SQL + " Contabilidade," + Chr(13)
            SQL = SQL + " IndsIt," + Chr(13)
            SQL = SQL + " Conta," + Chr(13)
            SQL = SQL + " CnpjCpf," + Chr(13)
            SQL = SQL + " Lalur," + Chr(13)
            SQL = SQL + " Lalurb," + Chr(13)
            SQL = SQL + " Padrao," + Chr(13)
            SQL = SQL + " SpedEcf," + Chr(13)
            SQL = SQL + " CtaDinamica," + Chr(13)
            SQL = SQL + " Lacs," + Chr(13)
            SQL = SQL + " Lacsb," + Chr(13)
            SQL = SQL + " CtaDinamicaIr," + Chr(13)
            SQL = SQL + " CtaDinamicaPJ," + Chr(13)
            SQL = SQL + " CtaDinamicaPRcs," + Chr(13)
            SQL = SQL + " CtaDinamicaPRcsll," + Chr(13)
            SQL = SQL + " CtaDinamicaPRes," + Chr(13)
            SQL = SQL + " CtaDinamicaPRir)" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " Redutor," + Chr(13)
            SQL = SQL + " Classificacao," + Chr(13)
            SQL = SQL + " Descricao," + Chr(13)
            SQL = SQL + " Elementar," + Chr(13)
            SQL = SQL + " Nivel," + Chr(13)
            SQL = SQL + " UMovimento," + Chr(13)
            SQL = SQL + " " + MSqlStr(EmpBase) + " AS     Empresa," + Chr(13)
            SQL = SQL + " Grupo," + Chr(13)
            SQL = SQL + " GrupoGeral," + Chr(13)
            SQL = SQL + " Sped," + Chr(13)
            SQL = SQL + " Contabilidade," + Chr(13)
            SQL = SQL + " IndSit," + Chr(13)
            SQL = SQL + " Conta," + Chr(13)
            SQL = SQL + " CnpjCpf," + Chr(13)
            SQL = SQL + " Lalur," + Chr(13)
            SQL = SQL + " Lalurb," + Chr(13)
            SQL = SQL + " Padrao," + Chr(13)
            SQL = SQL + " SpedEcf," + Chr(13)
            SQL = SQL + " CtaDinamica," + Chr(13)
            SQL = SQL + " LACS," + Chr(13)
            SQL = SQL + " LACSb," + Chr(13)
            SQL = SQL + " CtaDinamicaIr," + Chr(13)
            SQL = SQL + " CtaDinamicaPJ," + Chr(13)
            SQL = SQL + " CtaDinamicaPRcs," + Chr(13)
            SQL = SQL + " CtaDinamicaPRcsll," + Chr(13)
            SQL = SQL + " CtaDinamicaPRes," + Chr(13)
            SQL = SQL + " CtaDinamicaPRir" + Chr(13)
            SQL = SQL + " FROM   ContPlano" + Chr(13)
            SQL = SQL + " WHERE  Empresa='01'" + Chr(13)
            SQL = SQL + " AND    Redutor NOT IN (SELECT Redutor FROM   ContPlano WHERE  Empresa=" + MSqlStr(EmpBase) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsEmpBase.MoveNext
            '********************************************************************************************************************
        Wend
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Set TblConsEmpBase = Nothing
    '****************************************************************************************************************************
    Set TblConsEmpBase = Nothing
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = "   UPDATE ContPlano A SET" + Chr(13)
        SQL = SQL + "      Classificacao = B.Classificacao," + Chr(13)
        SQL = SQL + "      Descricao = B.Descricao," + Chr(13)
        SQL = SQL + "      Elementar = B.Elementar," + Chr(13)
        SQL = SQL + "      Nivel = B.Nivel," + Chr(13)
        SQL = SQL + "      UMovimento = B.UMovimento," + Chr(13)
        SQL = SQL + "      Grupo = B.Grupo," + Chr(13)
        SQL = SQL + "      GrupoGeral = B.GrupoGeral," + Chr(13)
        SQL = SQL + "      Sped = B.Sped," + Chr(13)
        SQL = SQL + "      Contabilidade = B.Contabilidade," + Chr(13)
        SQL = SQL + "      IndSit = B.IndSit," + Chr(13)
        SQL = SQL + "      Conta = B.Conta," + Chr(13)
        SQL = SQL + "      CnpjCpf = B.CnpjCpf," + Chr(13)
        SQL = SQL + "      Lalur = B.Lalur," + Chr(13)
        SQL = SQL + "      Lalurb = B.Lalurb," + Chr(13)
        SQL = SQL + "      Padrao = B.Padrao," + Chr(13)
        SQL = SQL + "      SpedEcf = B.SpedEcf," + Chr(13)
        SQL = SQL + "      CtaDinamica = B.CtaDinamica," + Chr(13)
        SQL = SQL + "      LACS = B.LACS," + Chr(13)
        SQL = SQL + "      LACSb = B.LACSb," + Chr(13)
        SQL = SQL + "      CtaDinamicaIr = B.CtaDinamicaIr," + Chr(13)
        SQL = SQL + "      CtaDinamicaPJ = B.CtaDinamicaPJ," + Chr(13)
        SQL = SQL + "      CtaDinamicaPRcs = B.CtaDinamicaPRcs," + Chr(13)
        SQL = SQL + "      CtaDinamicaPRcsll = B.CtaDinamicaPRcsll," + Chr(13)
        SQL = SQL + "      CtaDinamicaPRes = B.CtaDinamicaPRes," + Chr(13)
        SQL = SQL + "      CtaDinamicaPRir = B.CtaDinamicaPRir" + Chr(13)
        SQL = SQL + " FROM   ContPlano B" + Chr(13)
        SQL = SQL + " WHERE B.Empresa = '01'" + Chr(13)
        SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
        SQL = SQL + " AND   EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "               FROM   ContPlano B" + Chr(13)
        SQL = SQL + "               WHERE B.Empresa = '01'" + Chr(13)
        SQL = SQL + "               AND   A.Redutor = B.Redutor" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " AND   A.Empresa<>'01'"
    Else
        SQL = " UPDATE ContPlano A SET" + Chr(13)
        SQL = SQL + "(" + Chr(13)
        SQL = SQL + "   A.Classificacao," + Chr(13)
        SQL = SQL + "   A.Descricao," + Chr(13)
        SQL = SQL + "   A.Elementar," + Chr(13)
        SQL = SQL + "   A.Nivel," + Chr(13)
        SQL = SQL + "   A.UMovimento," + Chr(13)
        SQL = SQL + "   A.Grupo," + Chr(13)
        SQL = SQL + "   A.GrupoGeral," + Chr(13)
        SQL = SQL + "   A.Sped," + Chr(13)
        SQL = SQL + "   A.Contabilidade," + Chr(13)
        SQL = SQL + "   A.IndsIt," + Chr(13)
        SQL = SQL + "   A.Conta," + Chr(13)
        SQL = SQL + "   A.CnpjCpf," + Chr(13)
        SQL = SQL + "   A.Lalur," + Chr(13)
        SQL = SQL + "   A.Lalurb," + Chr(13)
        SQL = SQL + "   A.Padrao," + Chr(13)
        SQL = SQL + "   A.SpedEcf," + Chr(13)
        SQL = SQL + "   A.CtaDinamica," + Chr(13)
        SQL = SQL + "   A.Lacs," + Chr(13)
        SQL = SQL + "   A.Lacsb," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaIr," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaPJ," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaPRcs," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaPRcsll," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaPRes," + Chr(13)
        SQL = SQL + "   A.CtaDinamicaPRir" + Chr(13)
        SQL = SQL + " )=(SELECT" + Chr(13)
        SQL = SQL + "             B.Classificacao," + Chr(13)
        SQL = SQL + "             B.Descricao," + Chr(13)
        SQL = SQL + "             B.Elementar," + Chr(13)
        SQL = SQL + "             B.Nivel," + Chr(13)
        SQL = SQL + "             B.UMovimento," + Chr(13)
        SQL = SQL + "             B.Grupo," + Chr(13)
        SQL = SQL + "             B.GrupoGeral," + Chr(13)
        SQL = SQL + "             B.Sped," + Chr(13)
        SQL = SQL + "             B.Contabilidade," + Chr(13)
        SQL = SQL + "             B.IndsIt," + Chr(13)
        SQL = SQL + "             B.Conta," + Chr(13)
        SQL = SQL + "             B.CnpjCpf," + Chr(13)
        SQL = SQL + "             B.Lalur," + Chr(13)
        SQL = SQL + "             B.Lalurb," + Chr(13)
        SQL = SQL + "             B.Padrao," + Chr(13)
        SQL = SQL + "             B.SpedEcf," + Chr(13)
        SQL = SQL + "             B.CtaDinamica," + Chr(13)
        SQL = SQL + "             B.Lacs," + Chr(13)
        SQL = SQL + "             B.Lacsb," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaIr," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaPJ," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaPRcs," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaPRcsll," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaPRes," + Chr(13)
        SQL = SQL + "             B.CtaDinamicaPRir" + Chr(13)
        SQL = SQL + "             FROM   ContPlano B" + Chr(13)
        SQL = SQL + "             WHERE  B.Empresa='01'" + Chr(13)
        SQL = SQL + "             AND    A.Redutor=B.Redutor" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        SQL = SQL + "  WHERE  EXISTS(SELECT 1" + Chr(13)
        SQL = SQL + "                FROM   ContPlano B" + Chr(13)
        SQL = SQL + "                WHERE  B.Empresa='01'" + Chr(13)
        SQL = SQL + "                AND    A.Redutor=B.Redutor" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + "  AND    A.Empresa<>'01'" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub AjustarClassificacao()
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Elementar=" + MSqlStr("E")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        SQL = "UPDATE ContPlano SET " + Chr(13)
        SQL = SQL + " Classificacao = " + AspTip + Left(TblCons("Classificacao"), 6) + Left(TblCons("Redutor"), 5) + AspTip
        SQL = SQL + " WHERE"
        SQL = SQL + " Redutor = " + AspTip + TblCons("Redutor") + AspTip
        AbreTabela.SqlSELECT (SQL)
        TblCons.MoveNext
    Wend
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    TestaDuplicacao
    '****************************************************************************************************************************
    AjustarPlano
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
