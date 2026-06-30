VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivSpedPisCofinsApurPis 
   Caption         =   "Apuração de Ajustes do Pis/Cofins"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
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
   Icon            =   "FrmLivSpedPisCofinsApurPis.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraConsolidado 
      Height          =   3315
      Left            =   3900
      TabIndex        =   0
      Top             =   1350
      Width           =   3645
      Begin VB.CheckBox ChkConsolidado 
         Caption         =   "EMPRESAS CONSOLIDADAS"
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
         Height          =   285
         Left            =   300
         TabIndex        =   2
         Top             =   2100
         Width           =   3135
      End
      Begin Threed.SSCommand CmdIniciar 
         Height          =   525
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "Sair"
         Top             =   2610
         Width           =   3390
         _Version        =   65536
         _ExtentX        =   5980
         _ExtentY        =   926
         _StockProps     =   78
         Caption         =   "&Iniciar Processo"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofinsApurPis.frx":08CA
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Caption         =   "         ATENÇÃO !!!        MARQUE O FLAG CASO A EMPRESA SEJA CONSOLIDADA OU DESMARQUE CASO INDIVIDUAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   300
         TabIndex        =   1
         Top             =   330
         Width           =   3045
      End
   End
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   30
      TabIndex        =   4
      Top             =   0
      Width           =   11415
      Begin VB.CommandButton CmdSair 
         Height          =   555
         Left            =   10620
         Picture         =   "FrmLivSpedPisCofinsApurPis.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   98
         Top             =   5580
         Width           =   555
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   6195
         Left            =   90
         TabIndex        =   5
         Top             =   105
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   10927
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "PIS CRÉDITOS"
         TabPicture(0)   =   "FrmLivSpedPisCofinsApurPis.frx":0BF0
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraPisCredito"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "PIS DÉBITOS"
         TabPicture(1)   =   "FrmLivSpedPisCofinsApurPis.frx":0C0C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame3"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "COFINS CRÉDITOS"
         TabPicture(2)   =   "FrmLivSpedPisCofinsApurPis.frx":0C28
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraCofinsCredito"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "COFINS DÉBITOS"
         TabPicture(3)   =   "FrmLivSpedPisCofinsApurPis.frx":0C44
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Frame5"
         Tab(3).ControlCount=   1
         Begin VB.Frame Frame5 
            Height          =   5715
            Left            =   -74880
            TabIndex        =   75
            Top             =   330
            Width           =   11025
            Begin VB.CommandButton CmdGravarM620 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9850
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":0C60
               Style           =   1  'Graphical
               TabIndex        =   97
               ToolTipText     =   "Gravar"
               Top             =   5130
               Width           =   555
            End
            Begin VB.CommandButton CmdOkM620 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9280
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":0F6A
               Style           =   1  'Graphical
               TabIndex        =   96
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   8
               Left            =   1440
               MaxLength       =   20
               TabIndex        =   92
               Tag             =   "2"
               Top             =   4800
               Width           =   2180
            End
            Begin VB.TextBox TxtM620 
               Height          =   315
               Index           =   9
               Left            =   3645
               MaxLength       =   50
               TabIndex        =   93
               Tag             =   "2"
               Top             =   4800
               Width           =   7000
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2400
               MaxLength       =   2
               TabIndex        =   85
               Top             =   4000
               Width           =   520
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   6
               Left            =   1440
               MaxLength       =   19
               TabIndex        =   89
               Top             =   4410
               Width           =   2180
            End
            Begin VB.TextBox TxtM620 
               Height          =   345
               Index           =   7
               Left            =   1440
               MaxLength       =   100
               TabIndex        =   95
               Top             =   5190
               Width           =   7800
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   83
               Top             =   4000
               Width           =   1305
            End
            Begin VB.TextBox TxtM620 
               Height          =   345
               Index           =   5
               Left            =   4035
               TabIndex        =   87
               Top             =   4000
               Width           =   6600
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   84
               Top             =   4000
               Width           =   435
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   60
               MaxLength       =   1
               TabIndex        =   82
               ToolTipText     =   "0-Redução  1-Acréscimo"
               Top             =   4000
               Width           =   525
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   4
               Left            =   2955
               MaxLength       =   6
               TabIndex        =   86
               Top             =   4000
               Width           =   1050
            End
            Begin VB.ListBox ListaM620 
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               TabIndex        =   81
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   2610
               Width           =   10905
            End
            Begin VB.ListBox ListaM610 
               BackColor       =   &H00EFEFEF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   79
               Top             =   1510
               Width           =   10905
            End
            Begin VB.ListBox ListaM600 
               BackColor       =   &H00FFFFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   77
               Top             =   420
               Width           =   10905
            End
            Begin VB.Label Lbl620 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   91
               Top             =   4800
               Width           =   1125
            End
            Begin VB.Label Lbl620Des 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Index           =   6
               Left            =   3645
               TabIndex        =   90
               Top             =   4410
               Width           =   7005
            End
            Begin VB.Label Lbl620 
               AutoSize        =   -1  'True
               Caption         =   "&Inf.Complementar:"
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   94
               Top             =   5250
               Width           =   1290
            End
            Begin VB.Label Lbl620 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   88
               Top             =   4410
               Width           =   1200
            End
            Begin VB.Label LblM620 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   80
               Top             =   2400
               Width           =   10905
            End
            Begin VB.Label LblM610 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   78
               Top             =   1300
               Width           =   10905
            End
            Begin VB.Label LblM600 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   76
               Top             =   210
               Width           =   10905
            End
         End
         Begin VB.Frame FraCofinsCredito 
            Height          =   5715
            Left            =   -74880
            TabIndex        =   52
            Top             =   330
            Width           =   11025
            Begin VB.CommandButton CmdGravarM510 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9850
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":1834
               Style           =   1  'Graphical
               TabIndex        =   74
               ToolTipText     =   "Gravar"
               Top             =   5130
               Width           =   555
            End
            Begin VB.CommandButton CmdOkM510 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9280
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":1B3E
               Style           =   1  'Graphical
               TabIndex        =   73
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   8
               Left            =   1440
               MaxLength       =   20
               TabIndex        =   69
               Tag             =   "2"
               Top             =   4800
               Width           =   2180
            End
            Begin VB.TextBox TxtM510 
               Height          =   315
               Index           =   9
               Left            =   3645
               MaxLength       =   50
               TabIndex        =   70
               Tag             =   "2"
               Top             =   4800
               Width           =   7000
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   6
               Left            =   1440
               MaxLength       =   19
               TabIndex        =   66
               Top             =   4410
               Width           =   2180
            End
            Begin VB.TextBox TxtM510 
               Height          =   345
               Index           =   7
               Left            =   1440
               MaxLength       =   100
               TabIndex        =   72
               Top             =   5190
               Width           =   7800
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2400
               MaxLength       =   2
               TabIndex        =   62
               Top             =   4000
               Width           =   520
            End
            Begin VB.ListBox ListaM500 
               BackColor       =   &H00FFECFE&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   54
               Top             =   420
               Width           =   10905
            End
            Begin VB.ListBox ListaM505 
               BackColor       =   &H00FFD5FE&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   56
               Top             =   1510
               Width           =   10905
            End
            Begin VB.ListBox ListaM510 
               BackColor       =   &H00FFC0FF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               TabIndex        =   58
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   2610
               Width           =   10905
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   4
               Left            =   2955
               MaxLength       =   6
               TabIndex        =   63
               Top             =   4000
               Width           =   1050
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   60
               MaxLength       =   1
               TabIndex        =   59
               ToolTipText     =   "0-Redução  1-Acréscimo"
               Top             =   4000
               Width           =   525
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   61
               Top             =   4000
               Width           =   435
            End
            Begin VB.TextBox TxtM510 
               Height          =   345
               Index           =   5
               Left            =   4035
               TabIndex        =   64
               Top             =   4000
               Width           =   6600
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   60
               Top             =   4000
               Width           =   1305
            End
            Begin VB.Label Lbl510 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   68
               Top             =   4800
               Width           =   1125
            End
            Begin VB.Label Lbl510Des 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Index           =   6
               Left            =   3645
               TabIndex        =   67
               Top             =   4410
               Width           =   7005
            End
            Begin VB.Label Lbl510 
               AutoSize        =   -1  'True
               Caption         =   "&Inf.Complementar:"
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   71
               Top             =   5250
               Width           =   1290
            End
            Begin VB.Label Lbl510 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   65
               Top             =   4410
               Width           =   1200
            End
            Begin VB.Label LblM500 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   53
               Top             =   210
               Width           =   10905
            End
            Begin VB.Label LblM505 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   55
               Top             =   1300
               Width           =   10905
            End
            Begin VB.Label LblM510 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   57
               Top             =   2400
               Width           =   10905
            End
         End
         Begin VB.Frame Frame3 
            Height          =   5715
            Left            =   -74880
            TabIndex        =   29
            Top             =   330
            Width           =   11025
            Begin VB.CommandButton CmdGravarM220 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9850
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":2408
               Style           =   1  'Graphical
               TabIndex        =   51
               ToolTipText     =   "Gravar"
               Top             =   5130
               Width           =   555
            End
            Begin VB.CommandButton CmdOkM220 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9280
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":2712
               Style           =   1  'Graphical
               TabIndex        =   50
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   8
               Left            =   1440
               MaxLength       =   20
               TabIndex        =   46
               Tag             =   "2"
               Top             =   4800
               Width           =   2180
            End
            Begin VB.TextBox TxtM220 
               Height          =   315
               Index           =   9
               Left            =   3645
               MaxLength       =   50
               TabIndex        =   47
               Tag             =   "2"
               Top             =   4800
               Width           =   7000
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2400
               MaxLength       =   2
               TabIndex        =   39
               Top             =   4000
               Width           =   520
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   6
               Left            =   1440
               MaxLength       =   19
               TabIndex        =   43
               Top             =   4410
               Width           =   2180
            End
            Begin VB.TextBox TxtM220 
               Height          =   345
               Index           =   7
               Left            =   1440
               MaxLength       =   100
               TabIndex        =   49
               Top             =   5190
               Width           =   7800
            End
            Begin VB.ListBox ListaM200 
               BackColor       =   &H00E8FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   31
               Top             =   420
               Width           =   10905
            End
            Begin VB.ListBox ListaM210 
               BackColor       =   &H00BBFDF8&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   33
               Top             =   1510
               Width           =   10905
            End
            Begin VB.ListBox ListaM220 
               BackColor       =   &H00A3FCF5&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               TabIndex        =   35
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   2610
               Width           =   10905
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   4
               Left            =   2955
               MaxLength       =   6
               TabIndex        =   40
               Top             =   4000
               Width           =   1050
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   60
               MaxLength       =   1
               TabIndex        =   36
               ToolTipText     =   "0-Redução  1-Acréscimo"
               Top             =   4000
               Width           =   525
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   38
               Top             =   4000
               Width           =   435
            End
            Begin VB.TextBox TxtM220 
               Height          =   345
               Index           =   5
               Left            =   4035
               TabIndex        =   41
               Top             =   4000
               Width           =   6600
            End
            Begin VB.TextBox TxtM220 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   37
               Top             =   4000
               Width           =   1305
            End
            Begin VB.Label Lbl220 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   45
               Top             =   4800
               Width           =   1125
            End
            Begin VB.Label Lbl220Des 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Index           =   6
               Left            =   3645
               TabIndex        =   44
               Top             =   4410
               Width           =   7005
            End
            Begin VB.Label Lbl220 
               AutoSize        =   -1  'True
               Caption         =   "&Inf.Complementar:"
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   48
               Top             =   5250
               Width           =   1290
            End
            Begin VB.Label Lbl220 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   42
               Top             =   4410
               Width           =   1200
            End
            Begin VB.Label LblM200 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   30
               Top             =   210
               Width           =   10905
            End
            Begin VB.Label LblM210 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   32
               Top             =   1300
               Width           =   10905
            End
            Begin VB.Label LblM220 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   34
               Top             =   2400
               Width           =   10905
            End
         End
         Begin VB.Frame FraPisCredito 
            Height          =   5715
            Left            =   120
            TabIndex        =   6
            Top             =   330
            Width           =   11025
            Begin VB.CommandButton CmdGravarM110 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9850
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":2FDC
               Style           =   1  'Graphical
               TabIndex        =   28
               ToolTipText     =   "Gravar"
               Top             =   5130
               Width           =   555
            End
            Begin VB.CommandButton CmdOkM110 
               Enabled         =   0   'False
               Height          =   555
               Left            =   9280
               Picture         =   "FrmLivSpedPisCofinsApurPis.frx":32E6
               Style           =   1  'Graphical
               TabIndex        =   27
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   8
               Left            =   1440
               MaxLength       =   20
               TabIndex        =   23
               Tag             =   "2"
               Top             =   4800
               Width           =   2180
            End
            Begin VB.TextBox TxtM110 
               Height          =   315
               Index           =   9
               Left            =   3645
               MaxLength       =   50
               TabIndex        =   24
               Tag             =   "2"
               Top             =   4800
               Width           =   7000
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   6
               Left            =   1440
               MaxLength       =   19
               TabIndex        =   20
               Top             =   4410
               Width           =   2180
            End
            Begin VB.TextBox TxtM110 
               Height          =   345
               Index           =   7
               Left            =   1440
               MaxLength       =   100
               TabIndex        =   26
               Top             =   5190
               Width           =   7800
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2400
               MaxLength       =   2
               TabIndex        =   16
               Top             =   4000
               Width           =   520
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   14
               Top             =   4000
               Width           =   1305
            End
            Begin VB.TextBox TxtM110 
               Height          =   345
               Index           =   5
               Left            =   4035
               TabIndex        =   18
               Top             =   4000
               Width           =   6600
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   15
               Top             =   4000
               Width           =   435
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   60
               MaxLength       =   1
               TabIndex        =   13
               ToolTipText     =   "0-Redução  1-Acréscimo"
               Top             =   4000
               Width           =   525
            End
            Begin VB.TextBox TxtM110 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   4
               Left            =   2955
               MaxLength       =   6
               TabIndex        =   17
               Top             =   4000
               Width           =   1050
            End
            Begin VB.ListBox ListaM110 
               BackColor       =   &H00FFFFC0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               TabIndex        =   12
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   2610
               Width           =   10905
            End
            Begin VB.ListBox ListaM105 
               BackColor       =   &H00FEFFDF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   10
               Top             =   1510
               Width           =   10905
            End
            Begin VB.ListBox ListaM100 
               BackColor       =   &H00FFFFF9&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   60
               TabIndex        =   8
               Top             =   420
               Width           =   10905
            End
            Begin VB.Label Lbl110 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   22
               Top             =   4800
               Width           =   1125
            End
            Begin VB.Label Lbl110Des 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Index           =   6
               Left            =   3645
               TabIndex        =   21
               Top             =   4410
               Width           =   7005
            End
            Begin VB.Label Lbl110 
               AutoSize        =   -1  'True
               Caption         =   "&Inf.Complementar:"
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   25
               Top             =   5250
               Width           =   1290
            End
            Begin VB.Label Lbl110 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   19
               Top             =   4410
               Width           =   1200
            End
            Begin VB.Label LblM110 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   11
               Top             =   2400
               Width           =   10905
            End
            Begin VB.Label LblM105 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   9
               Top             =   1300
               Width           =   10905
            End
            Begin VB.Label LblM100 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   285
               Left            =   60
               TabIndex        =   7
               Top             =   210
               Width           =   10905
            End
         End
      End
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsApurPis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ClickOk                                                                    As Boolean
Dim CodCont                                                                    As String
Dim DataInicio                                                                 As String
Dim DataTermino                                                                As String
Dim EmpresaConsolidada                                                         As String
Dim Ms                                                                         As String
Dim MsReplicar                                                                 As String
Dim NatBcCred                                                                  As String
Dim Presumido                                                                  As Boolean
Dim Registro                                                                   As Variant
Dim Regs                                                                       As String
Dim Replicado                                                                  As Boolean
Dim TabPress                                                                   As Integer
Dim DigitouM110                                                                As Boolean
Dim GravouM110                                                                 As Boolean
Dim DigitouM220                                                                As Boolean
Dim GravouM220                                                                 As Boolean
Dim DigitouM510                                                                As Boolean
Dim GravouM510                                                                 As Boolean
Dim DigitouM620                                                                As Boolean
Dim GravouM620                                                                 As Boolean
Dim LstIndexM100                                                               As Integer
Dim LstIndexM105                                                               As Integer
Dim LstIndexM200                                                               As Integer
Dim LstIndexM215                                                               As Integer
'********************************************************************************************************************************

'********************************************************************************************************************************
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    DataInicio = MDataPri(TblWorkEmp("Data"))
    DataTermino = MDataUlt(TblWorkEmp("Data"))
    TabLivSpedPisCofinsApur = "LivSpedPisCofinsApur" + Format(TblWorkEmp("Data"), "MMYY")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM   LivCadEmpresa  WHERE  Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TabNavegacao.Visible = False
    '****************************************************************************************************************************
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
        Presumido = False
        TabPress = 0
        TabNavegacao.Tab = 0
    Else
        Presumido = True
        TabPress = 1
        TabNavegacao.Tab = 1
    End If
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE  Empresa='00'" + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        ChkConsolidado.Value = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    EmpConsolidada
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM110(0).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdOkM110.Enabled = False
    CmdGravarM110.Enabled = False
    '****************************************************************************************************************************
    DigitouM110 = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM220(0).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdOkM220.Enabled = False
    CmdGravarM220.Enabled = False
    '****************************************************************************************************************************
    DigitouM220 = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM510(0).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdOkM510.Enabled = False
    CmdGravarM510.Enabled = False
    '****************************************************************************************************************************
    DigitouM510 = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM620(0).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdOkM620.Enabled = False
    CmdGravarM620.Enabled = False
    '****************************************************************************************************************************
    DigitouM620 = False
    '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub ChkConsolidado_Click()
    EmpConsolidada
End Sub
'*******************************************************************************************************************************
Private Sub EmpConsolidada()
    If ChkConsolidado.Value = 1 Then
       EmpresaConsolidada = "00"
       Me.Caption = "Apuração de Ajustes do Pis/Cofins-EMPRESAS CONSOLIDADAS"
    Else
       EmpresaConsolidada = TblWorkEmp("Empresa")
       Me.Caption = "Apuração de Ajustes do Pis/Cofins"
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdIniciar_Click()
    '****************************************************************************************************************************
    FraConsolidado.Visible = False
    '****************************************************************************************************************************
    CarregaListaM100
    CarregaListaM200
    CarregaListaM500
    CarregaListaM600
    '****************************************************************************************************************************
    TabNavegacao.Visible = True
    '****************************************************************************************************************************
    If Presumido = True Then
        TabNavegacao.Tab = 1
    Else
        TabNavegacao.Tab = 0
    End If
End Sub

'********************************************************************************************************************************
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    For A = 0 To 5
        If TxtM110(A) = "" Then
            For B = 0 To 7
                TxtM110(B) = ""
                TxtM110(B).Enabled = False
            Next B
            Exit For
        End If
    Next A
    '****************************************************************************************************************************
    For A = 0 To 5
        If TxtM220(A) = "" Then
            For B = 0 To 7
                TxtM220(B) = ""
                TxtM220(B).Enabled = False
            Next B
            Exit For
        End If
    Next A
   '****************************************************************************************************************************
    For A = 0 To 5
        If TxtM510(A) = "" Then
            For B = 0 To 7
                TxtM510(B) = ""
                TxtM510(B).Enabled = False
            Next B
            Exit For
        End If
    Next A
    '****************************************************************************************************************************
    For A = 0 To 5
        If TxtM620(A) = "" Then
            For B = 0 To 7
                TxtM620(B) = ""
                TxtM620(B).Enabled = False
            Next B
            Exit For
        End If
    Next A
    '****************************************************************************************************************************
    TabPress = TabNavegacao.Tab
    '****************************************************************************************************************************
    If Presumido = True Then
        If TabNavegacao.Tab = 0 Or TabNavegacao.Tab = 2 Then
            TabNavegacao.Tab = TabNavegacao.Tab + 1
            MsgBox "Presumido não há Créditos", , "Atenção !!!"
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'************************************************* M100 *************************************************************************
'********************************************************************************************************************************
Private Sub CarregaListaM100()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM100 = "REGISTRO CODCRED INDCRE   VR.PIS   ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
    ListaM100.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,CodCred,IndCredOri,VlBcPis,AliqPis,VlCred,VlAjusAcres,VlAjusReduc,SldCred" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + " "
            Ms = Ms + MLeftSt(TblCons("CodCred"), 3) + "     "
            Ms = Ms + MLeftSt(TblCons("IndCredOri"), 1) + " "
            Ms = Ms + PFormat(TblCons("VlBcPis"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("AliqPis"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlCred"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusAcres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("SldCred"), "9999999#,##") + " "
            ListaM100.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If (ListaM100.ListCount <= 0) Then
        Exit Sub
    End If
    ListaM100.ListIndex = 0
    ListaM100.TopIndex = 0
End Sub
Private Sub ListaM100_Click()
    CmdOkM110.Enabled = False
    CmdGravarM110.Enabled = False
    LstIndexM100 = ListaM100.ListIndex
    For ALoop = 0 To 9
        TxtM110(ALoop).Enabled = False
    Next ALoop
    For ALoop = 0 To 9
        TxtM110(ALoop) = ""
    Next ALoop
    Lbl110Des(6) = ""
    CarregaListaM105
End Sub
Private Sub ListaM105_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaM105_Click
    End If
End Sub
Private Sub ListaM105_Click()
    Regs = Left(ListaM100.List(ListaM100.ListIndex), 10)
    NatBcCred = Mid(ListaM105.List(ListaM105.ListIndex), 5, 2)
    LstIndexM105 = ListaM105.ListIndex
    CarregaListaM110
    ClickOk = False
    CmdOkM110.Enabled = True
    CmdGravarM110.Enabled = False
    For ALoop = 0 To 9
        TxtM110(ALoop).Enabled = True
    Next ALoop
    TxtM110(0).SetFocus
End Sub
Private Sub CarregaListaM105()
    LblM105 = "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
    ListaM105.Clear
    ListaM110.Clear
    '****************************************************************************************************************************
    SQL = " SELECT NatBcCred,CstPis,VlBcPisTot,VlBcPisNc,VlBcPis" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM105" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM100.List(ListaM100.ListIndex), 10)) + Chr(13)
    SQL = SQL + " ORDER BY NatBcCred"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "    " + MLeftSt(TblCons("NatBcCred"), 2) + "        "
            Ms = Ms + MLeftSt(TblCons("CstPis"), 2) + "        "
            Ms = Ms + PFormat(TblCons("VlBcPisTot"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcPisNc"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcPis"), "9999999#,##") + "        "
            ListaM105.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM105.ListIndex = -1
    ListaM105.TopIndex = 0
End Sub
Private Sub CarregaListaM110()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM110(0) = ""
    TxtM110(1) = ""
    TxtM110(2) = ""
    TxtM110(3) = ""
    TxtM110(4) = ""
    TxtM110(5) = ""
    TxtM110(6) = ""
    TxtM110(7) = ""
    TxtM110(8) = ""
    TxtM110(9) = ""
    Lbl110Des(6) = ""
    '****************************************************************************************************************************
    LblM110 = "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
    ListaM110.Clear
    '****************************************************************************************************************************
    DigitouM110 = False
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM110" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    NatBcCred=" + MSqlStr(NatBcCred) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM100.List(ListaM100.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("CstPis"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60) + " "
            Ms = Ms + MLeftSt(TblCons("Cod_Cta"), 19) + " "
            Ms = Ms + MLeftSt(TblCons("Info_Compl"), 100) + " "
            Ms = Ms + MLeftSt(TblCons("ContaContabil"), 20) + " "
            Ms = Ms + MLeftSt(TblCons("ContaDescricao"), 50) + " "
            ListaM110.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM110.ListIndex = -1
    ListaM110.TopIndex = 0
End Sub
Private Sub ListaM110_Click()
    If ListaM105.ListIndex < 0 And ClickOk = False Then
        ClickOk = True
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM110.ListIndex = -1
        ListaM105.SetFocus
        Exit Sub
    End If
    TxtM110(0) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 3, 1))
    TxtM110(1) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 6, 12))
    TxtM110(2) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 20, 2))
    TxtM110(3) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 25, 2))
    TxtM110(4) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 28, 6))
    TxtM110(5) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 35, 60))
    TxtM110(6) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 96, 19))
    TxtM110(7) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 116, 100))
    TxtM110(8) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 216, 20))
    TxtM110(9) = Trim(Mid(ListaM110.List(ListaM110.ListIndex), 236, 50))
    If TxtM110(6) <> "" Then
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM110(6)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Lbl110Des(6) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
    CmdOkM110.Enabled = True
    CmdGravarM110.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM110(0).Enabled = True
    Next ALoop
    '****************************************************************************************************************************
    TxtM110(0).SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub ListaM110_DblClick()
    '****************************************************************************************************************************
    TxtM110(0) = ""
    TxtM110(1) = ""
    TxtM110(2) = ""
    TxtM110(3) = ""
    TxtM110(4) = ""
    TxtM110(5) = ""
    TxtM110(6) = ""
    TxtM110(7) = ""
    TxtM110(8) = ""
    TxtM110(9) = ""
    Lbl110Des(6) = ""
    '****************************************************************************************************************************
    CmdOkM110.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Excluir o Lançamento ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbNo Then Exit Sub
    '****************************************************************************************************************************
    ListaM110.RemoveItem (ListaM110.ListIndex)
    '****************************************************************************************************************************
    Gravar110
    '****************************************************************************************************************************
    CmdOkM110.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub Gravar110()
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM110(0) = ""
    TxtM110(1) = ""
    TxtM110(2) = ""
    TxtM110(3) = ""
    TxtM110(4) = ""
    TxtM110(5) = ""
    TxtM110(6) = ""
    TxtM110(7) = ""
    TxtM110(8) = ""
    TxtM110(9) = ""
    Lbl110Des(6) = ""
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM110" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    NatBcCred=" + MSqlStr(NatBcCred) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM100.List(ListaM100.ListIndex), 34, 6)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    For A = 0 To ListaM110.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM110(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " NatBcCred," + Chr(13)
        SQL = SQL + " CodCred," + Chr(13)
        SQL = SQL + " IndCredOri," + Chr(13)
        SQL = SQL + " AliqPis," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " CstPis," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " Cod_Cta," + Chr(13)
        SQL = SQL + " ContaContabil," + Chr(13)
        SQL = SQL + " ContaDescricao," + Chr(13)
        SQL = SQL + " Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM100.List(ListaM100.ListIndex), 10)) + "," + Chr(13)                                                            'Registro
        SQL = SQL + MSqlStr(EmpresaConsolidada) + "," + Chr(13)                                                                                       'Empresa
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'Data
        SQL = SQL + MSqlStr(NatBcCred) + "," + Chr(13)                                                                                                'NatbcCred
        SQL = SQL + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 12, 3)) + "," + Chr(13)                                                          'CodCred
        SQL = SQL + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 20, 1)) + "," + Chr(13)                                                          'IndCredOri
        SQL = SQL + MSqlNum(Mid(ListaM100.List(ListaM100.ListIndex), 34, 6)) + "," + Chr(13)                                                          'AliqPis
        SQL = SQL + MSqlStr(Mid(ListaM110.List(A), 3, 1)) + "," + Chr(13)                                                                             'IndAj
        SQL = SQL + MSqlNum(Mid(ListaM110.List(A), 6, 12)) + "," + Chr(13)                                                                            'VlAj
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 20, 2))) + "," + Chr(13)                                                                      'CodAj
        SQL = SQL + MSqlStr(Mid(ListaM110.List(A), 25, 2)) + "," + Chr(13)                                                                            'CstPis
        SQL = SQL + MSqlStr(Mid(ListaM110.List(A), 28, 6)) + "," + Chr(13)                                                                            'NumDoc
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 35, 60))) + "," + Chr(13)                                                                     'DescrAj
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'DtRef
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 96, 19))) + "," + Chr(13)                                                                     'Cod_Cta
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 216, 20))) + "," + Chr(13)                                                                    'ContaContabil
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 236, 50))) + "," + Chr(13)                                                                    'ContaDescricao
        SQL = SQL + MSqlStr(Trim(Mid(ListaM110.List(A), 116, 100))) + ")" + Chr(13)                                                                   'Info_Compl
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    CalcularM110
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub CalcularM110()
    If Not TabelaExiste(TabLivSpedPisCofinsApur) Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM110" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM100.List(ListaM100.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlAjReduc = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM110" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM100.List(ListaM100.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM100.List(ListaM100.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlAjAcres = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
    SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
    SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Left(ListaM100.List(ListaM100.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
    SQL = SQL + " IndDescCred=" + MSqlStr(0) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Left(ListaM100.List(ListaM100.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
    SQL = SQL + " VlCredDisp=VlCred+VlAjusAcres-VlAjusReduc-VlCredDif" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
    SQL = SQL + " VlCredDesc=VlCredDisp" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
    SQL = SQL + " SldCred=VlCredDisp-VlCredDesc" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlTotCredDesc = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    CalculoAjusteM100
    '****************************************************************************************************************************
    CarregaListaM100
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CalculoAjusteM100()
        Exit Sub
        SQL = " SELECT CodCred,SUM(VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " GROUP BY CodCred" + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1100.EOF) Then
           TblCons1100.MoveFirst
           While Not (TblCons1100.EOF)
                '****************************************************************************************************************
                VLCREDDESCEFD = MVal(TblCons1100("VlCredDescEfd"))
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                SQL = SQL + " VlCredDesc = " + MSqlNum(VLCREDDESCEFD) + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1100("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                SQL = SQL + " SldCred = VlCredDisp - VlCredDesc" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1100("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                SQL = SQL + " IndDescCred = DECODE (NVL(SldCred,0),0,'0','1')" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1100("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                TblCons1100.MoveNext
                '****************************************************************************************************************
           Wend
        End If
        Set TblCons1100 = Nothing
End Sub
'********************************************************************************************************************************
Private Sub TxtM110_GotFocus(Index As Integer)
    If Index = 0 Then
        ClickOk = False
    End If
    If Index = 2 Or Index = 6 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtM110(Index).SelStart = 0
    TxtM110(Index).SelLength = Len(TxtM110(Index))
    TxtM110(Index).BackColor = &H80000016
End Sub
Private Sub TxtM110_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM110(2) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM110(2)
            FrmGridLivSpedPisCofinsAjusTPisCof.Show
        End If
    End If
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM110(6) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM110(6)
            FrmGridContSpedEcfPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtM110_KeyPress(Index As Integer, KeyAscii As Integer)
    If TxtM110(Index).Enabled = False Then Exit Sub
    If ListaM105.ListIndex < 0 Then
        KeyAscii = 0
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM105.SetFocus
        Exit Sub
    End If
    If ListaM100.ListCount = 0 Then
        KeyAscii = 0
        MsgBox "Faça a Apuração", vbExclamation, "Atenção !!!"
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
End Sub
Private Sub TxtM110_LostFocus(Index As Integer)
    MensStatusBar ""
    TxtM110(Index).BackColor = &H80000005
    If TxtM110(Index) = "" Then Exit Sub
    If Index = 0 Then
        TxtM110(Index) = PFormat(TxtM110(Index), "#")
        If Not (TxtM110(Index) = "0" Or TxtM110(Index) = "1") Then
            TxtM110(Index).SetFocus
            Exit Sub
        End If
    End If
    If Index = 1 Then TxtM110(Index) = PFormat(TxtM110(Index), "99999999#,##")
    If Index = 2 Then
        If TxtM110(Index) = "" Then Exit Sub
        TxtM110(Index) = Trim(TxtM110(Index))
        SQL = " SELECT * FROM   LivSpedPisCofinsAjusTPisCof WHERE  Codigo=" + MSqlStr(TxtM110(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM110(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "AJUSTE"
            TxtM110(Index + 1).SelStart = 0
            TxtM110(Index + 1).SelLength = Len(TxtM110(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 3 Then
        If TxtM110(Index) = "" Then Exit Sub
        If TxtM110(Index) < "50" Then
            MsgBox "Cst Invalido", vbExclamation, "Atenção !!!"
            TxtM110(Index).SetFocus
            Exit Sub
        End If
        SQL = " SELECT * FROM   LivSTributariaPisCofins WHERE  Codigo=" + MSqlStr(TxtM110(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM110(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "CST"
            TxtM110(Index + 1).SelStart = 0
            TxtM110(Index + 1).SelLength = Len(TxtM110(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 4 Then TxtM110(Index) = PFormat(TxtM110(Index), "######")
    If Index = 6 Then
        If TxtM110(Index) = "" Then Exit Sub
        TxtM110(Index) = Trim(TxtM110(Index))
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM110(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM110(Index).SetFocus
        Else
            Lbl110Des(Index) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdOkM110_Click()
    '****************************************************************************************************************************
    If TxtM110(0) = "" Then TxtM110(0).SetFocus: Exit Sub
    If TxtM110(1) = "" Then TxtM110(1).SetFocus: Exit Sub
    If TxtM110(2) = "" Then TxtM110(2).SetFocus: Exit Sub
    If TxtM110(3) = "" Then TxtM110(3).SetFocus: Exit Sub
    If TxtM110(4) = "" Then TxtM110(4).SetFocus: Exit Sub
    If TxtM110(5) = "" Then TxtM110(5).SetFocus: Exit Sub
    If TxtM110(6) = "" Then TxtM110(6).SetFocus: Exit Sub
    If TxtM110(8) = "" Then TxtM110(8).SetFocus: Exit Sub
    If TxtM110(9) = "" Then TxtM110(9).SetFocus: Exit Sub
    If TxtM110(7) = "" Then TxtM110(7).SetFocus: Exit Sub
    '****************************************************************************************************************************
    Ms = "  " + TxtM110(0) + "   "
    Ms = Ms + PFormat(TxtM110(1), "9999999#,##") + "  "
    Ms = Ms + MLeftSt(TxtM110(2), 2) + "   "
    Ms = Ms + MLeftSt(TxtM110(3), 2) + " "
    Ms = Ms + MLeftSt(TxtM110(4), 6) + " "
    Ms = Ms + MLeftSt(TxtM110(5), 60) + " "
    Ms = Ms + MLeftSt(TxtM110(6), 19) + " "
    Ms = Ms + MLeftSt(TxtM110(7), 100) + " "
    Ms = Ms + MLeftSt(TxtM110(8), 20) + " "
    Ms = Ms + MLeftSt(TxtM110(9), 50) + " "
    '****************************************************************************************************************************
    MsReplicar = Ms
    '****************************************************************************************************************************
    For A = 0 To ListaM110.ListCount - 1
        If Trim(ListaM110.List(A)) = Trim(Ms) Then
            ListaM110.ListIndex = A
            CmdOkM110.Enabled = False
            If DigitouM110 = True Then GoTo 1000
            For ALoop = 0 To 9
                TxtM110(ALoop) = ""
            Next ALoop
            Lbl110Des(6) = ""
            '********************************************************************************************************************
            ListaM110.ListIndex = -1
            '********************************************************************************************************************
            ListaM105.SetFocus
            '********************************************************************************************************************
            GoTo 1000
        End If
    Next A
    '****************************************************************************************************************************
    DigitouM110 = True
    GravouM110 = False
    '****************************************************************************************************************************
    ListaM110.AddItem (Ms)
    '****************************************************************************************************************************
    ListaM110.ListIndex = ListaM110.ListCount - 1
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    CmdOkM110.Enabled = False
    For ALoop = 0 To 9
        TxtM110(0).Enabled = False
    Next ALoop
    CmdGravarM110.Enabled = True
    '****************************************************************************************************************************
    CmdGravarM110.SetFocus
End Sub
Private Sub CmdGravarM110_Click()
    '****************************************************************************************************************************
    GravouM110 = True
    DigitouM110 = False
    '****************************************************************************************************************************
    Gravar110
    '****************************************************************************************************************************
    CmdGravarM110.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Replicar para Cofins ???", vbQuestion + vbYesNo, "Atenção!")
    '****************************************************************************************************************************
    If Msg = vbYes Then
        '************************************************************************************************************************
        For ALoop = 0 To ListaM500.ListCount - 1
           If Left(ListaM100.List(LstIndexM100), 10) = Left(ListaM500.List(ALoop), 10) Then
              ListaM500.ListIndex = ALoop
              GoTo 1000
           End If
        Next ALoop
        MsgBox "Não é possivel Replicar", vbExclamation, "Atenção !!!"
       Exit Sub
       '************************************************************************************************************************
1000
       '************************************************************************************************************************
       For ALoop = 0 To ListaM505.ListCount - 1
           If Mid(ListaM105.List(LstIndexM105), 5, 2) = Mid(ListaM505.List(ALoop), 5, 2) Then
              ListaM505.ListIndex = ALoop
              GoTo 2000
           End If
       Next ALoop
       MsgBox "Não é possivel Replicar", vbExclamation, "Atenção !!!"
       Exit Sub
       '************************************************************************************************************************
2000
       '************************************************************************************************************************
        Ms = MsReplicar
        ListaM510.AddItem (Ms)
        ListaM510.ListIndex = ListaM510.ListCount - 1
        Replicado = True
        TabNavegacao.Tab = 2
        '************************************************************************************************************************
        CmdOkM510.Enabled = False
        CmdGravarM510.Enabled = True
        '************************************************************************************************************************
        CmdGravarM510.SetFocus
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM110(ALoop) = ""
    Next ALoop
    '****************************************************************************************************************************
End Sub
Private Sub CmdGravarM110_LostFocus()
    If GravouM110 = False Then
        '************************************************************************************************************************
        TxtM110(0) = ""
        TxtM110(1) = ""
        TxtM110(2) = ""
        TxtM110(3) = ""
        TxtM110(4) = ""
        TxtM110(5) = ""
        TxtM110(6) = ""
        TxtM110(7) = ""
        TxtM110(8) = ""
        TxtM110(9) = ""
        Lbl110Des(6) = ""
        '************************************************************************************************************************
        ListaM110.RemoveItem (ListaM110.ListCount - 1)
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
'************************************************* M200 *************************************************************************
'********************************************************************************************************************************
Private Sub CarregaListaM200()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM200 = "REGISTRO VLTOTCONTNCPER VLTOTCREDDESC VLTOTCREDDESCANT VLTOTCONTNCDEV VLTOTCONTREC"
    ListaM200.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,VlTotContNcPer,VlTotCredDesc,VlTotCredDescAnt,VlTotContNcDev,VlTotContRec" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContNcPer"), "9999999#,##") + "   "
            Ms = Ms + PFormat(TblCons("VlTotCredDesc"), "9999999#,##") + "      "
            Ms = Ms + PFormat(TblCons("VlTotCredDescAnt"), "9999999#,##") + "    "
            Ms = Ms + PFormat(TblCons("VlTotContNcDev"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContRec"), "9999999#,##") + "   "
            ListaM200.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If (ListaM200.ListCount <= 0) Then
        Exit Sub
    End If
    ListaM200.ListIndex = 0
    ListaM200.TopIndex = 0
End Sub
Private Sub ListaM200_Click()
    CmdOkM220.Enabled = False
    CmdGravarM220.Enabled = False
    LstIndexM200 = ListaM200.ListIndex
    For ALoop = 0 To 9
        TxtM220(ALoop).Enabled = False
    Next ALoop
    For ALoop = 0 To 9
        TxtM220(ALoop) = ""
    Next ALoop
    Lbl220Des(6) = ""
    CarregaListaM210
End Sub
Private Sub ListaM210_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaM210_Click
    End If
End Sub
Private Sub ListaM210_Click()
    Regs = Left(ListaM200.List(ListaM200.ListIndex), 10)
    CodCont = Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)
    LstIndexM210 = ListaM210.ListIndex
    CarregaListaM220
    ClickOk = False
    CmdOkM220.Enabled = True
    CmdGravarM220.Enabled = False
    For ALoop = 0 To 9
        TxtM220(ALoop).Enabled = True
    Next ALoop
    TxtM220(0).SetFocus
End Sub
Private Sub CarregaListaM210()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM210 = "CODCONT   VLRECBRT    VLBCCONT ALIQPIS  VLCONTAPUR VLAJUSACRES VLAJUSREDUC   VLCONTPER"
    ListaM210.Clear
    ListaM220.Clear
    '****************************************************************************************************************************
    DigitouM220 = False
    '****************************************************************************************************************************
    SQL = " SELECT CodCont,VlRecBrt,VlBcCont,AliqPis,VlContApur,VlAjusACres,VlAjusReduc,VlContPer" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM210" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY CodCont" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("CodCont"), 2) + "   "
            Ms = Ms + PFormat(TblCons("VlRecBrt"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlBcCont"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("AliqPis"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlContApur"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusACres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlContPer"), "9999999#,##") + " "
            ListaM210.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM210.ListIndex = -1
    ListaM210.TopIndex = 0
End Sub
Private Sub CarregaListaM220()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM220(0) = ""
    TxtM220(1) = ""
    TxtM220(2) = ""
    TxtM220(3) = ""
    TxtM220(4) = ""
    TxtM220(5) = ""
    TxtM220(6) = ""
    TxtM220(7) = ""
    TxtM220(8) = ""
    TxtM220(9) = ""
    Lbl220Des(6) = ""
    '****************************************************************************************************************************
    LblM220 = "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
    ListaM220.Clear
    '****************************************************************************************************************************
    DigitouM220 = False
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM220" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont=" + MSqlStr(CodCont) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("CstPis"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60) + " "
            Ms = Ms + MLeftSt(TblCons("Cod_Cta"), 19) + " "
            Ms = Ms + MLeftSt(TblCons("Info_Compl"), 100) + " "
            Ms = Ms + MLeftSt(TblCons("ContaContabil"), 20) + " "
            Ms = Ms + MLeftSt(TblCons("ContaDescricao"), 50) + " "
            ListaM220.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM220.ListIndex = -1
    ListaM220.TopIndex = 0
End Sub
Private Sub ListaM220_Click()
    If ListaM210.ListIndex < 0 And ClickOk = False Then
        ClickOk = True
        MsgBox "Selecione uma Conta Referêncial", vbExclamation, "Atenção !!!"
        ListaM220.ListIndex = -1
        ListaM210.SetFocus
        Exit Sub
    End If
    TxtM220(0) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 3, 1))
    TxtM220(1) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 6, 12))
    TxtM220(2) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 20, 2))
    TxtM220(3) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 25, 2))
    TxtM220(4) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 28, 6))
    TxtM220(5) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 35, 60))
    TxtM220(6) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 96, 19))
    TxtM220(7) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 116, 100))
    TxtM220(8) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 216, 20))
    TxtM220(9) = Trim(Mid(ListaM220.List(ListaM220.ListIndex), 236, 50))
    If TxtM220(6) <> "" Then
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM220(6)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Lbl220Des(6) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
    CmdOkM220.Enabled = True
    CmdGravarM220.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM220(0).Enabled = True
    Next ALoop
    '****************************************************************************************************************************
    TxtM220(0).SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub ListaM220_DblClick()
    '****************************************************************************************************************************
    TxtM220(0) = ""
    TxtM220(1) = ""
    TxtM220(2) = ""
    TxtM220(3) = ""
    TxtM220(4) = ""
    TxtM220(5) = ""
    TxtM220(6) = ""
    TxtM220(7) = ""
    TxtM220(8) = ""
    TxtM220(9) = ""
    Lbl220Des(6) = ""
    '****************************************************************************************************************************
    CmdOkM220.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Excluir o Lançamento ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbNo Then Exit Sub
    '****************************************************************************************************************************
    ListaM220.RemoveItem (ListaM220.ListIndex)
    '****************************************************************************************************************************
    Gravar220
    '****************************************************************************************************************************
    CmdOkM220.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub Gravar220()
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM220(0) = ""
    TxtM220(1) = ""
    TxtM220(2) = ""
    TxtM220(3) = ""
    TxtM220(4) = ""
    TxtM220(5) = ""
    TxtM220(6) = ""
    TxtM220(7) = ""
    TxtM220(8) = ""
    TxtM220(9) = ""
    Lbl220Des(6) = ""
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM220" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont=" + MSqlStr(CodCont) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    For A = 0 To ListaM220.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM220(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " CodCont," + Chr(13)
        SQL = SQL + " AliqPis," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " CstPis," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " Cod_Cta," + Chr(13)
        SQL = SQL + " ContaContabil," + Chr(13)
        SQL = SQL + " ContaDescricao," + Chr(13)
        SQL = SQL + " Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM200.List(ListaM200.ListIndex), 10)) + "," + Chr(13)                                                            'Registro
        SQL = SQL + MSqlStr(EmpresaConsolidada) + "," + Chr(13)                                                                                       'Empresa
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'Data
        SQL = SQL + MSqlStr(CodCont) + "," + Chr(13)                                                                                                  'CodCont
        SQL = SQL + MSqlNum(Mid(ListaM210.List(ListaM200.ListIndex), 32, 6)) + "," + Chr(13)                                                          'AliqPis
        SQL = SQL + MSqlStr(Mid(ListaM220.List(A), 3, 1)) + "," + Chr(13)                                                                             'IndAj
        SQL = SQL + MSqlNum(Mid(ListaM220.List(A), 6, 12)) + "," + Chr(13)                                                                            'VlAj
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 20, 2))) + "," + Chr(13)                                                                      'CodAj
        SQL = SQL + MSqlStr(Mid(ListaM220.List(A), 25, 2)) + "," + Chr(13)                                                                            'CstPis
        SQL = SQL + MSqlStr(Mid(ListaM220.List(A), 28, 6)) + "," + Chr(13)                                                                            'NumDoc
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 35, 60))) + "," + Chr(13)                                                                     'DescrAj
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'DtRef
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 96, 19))) + "," + Chr(13)                                                                     'Cod_Cta
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 216, 20))) + "," + Chr(13)                                                                    'ContaContabil
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 236, 50))) + "," + Chr(13)                                                                    'ContaDescricao
        SQL = SQL + MSqlStr(Trim(Mid(ListaM220.List(A), 116, 100))) + ")" + Chr(13)                                                                   'Info_Compl
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    CalcularM210
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub CalcularM210()
    If Not TabelaExiste(TabLivSpedPisCofinsApur) Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    If Presumido = False Then
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM220" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM210.List(ListaM210.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjReduc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM220" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM210.List(ListaM210.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjAcres = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
        SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(Total)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    CstPis<50" + Chr(13)
        If Mid(ListaM210.List(ListaM210.ListIndex), 3, 2) = "01" Then
            SQL = SQL + " AND    AliqPis>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlRecBrt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlRecBrt=" + MSqlNum(VlRecBrt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(BasePis)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    CstPis<50" + Chr(13)
        If Mid(ListaM210.List(ListaM210.ListIndex), 3, 2) = "01" Then
            SQL = SQL + " AND    AliqPis>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlBcCont = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlBcCont=" + MSqlNum(VlBcCont) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       'SQL = " SELECT SUM(Pis)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
       'SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
       'SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
       'SQL = SQL + " AND    CstPis<50" + Chr(13)
       'Set TblCons = AbreTabela.SqlSELECT(SQL)
       'VlContApur = TblCons("Total")
       'Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ROUND((NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReducBcPis,0)) * AliqPis/100,2)" + Chr(13)
        SQL = SQL + " FROM LivSpedPisCofinsM210" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContApur = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlContApur=" + MSqlNum(VlContApur) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlContPer = NVL (VlContApur,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReduc,0) - NVL (VlContDifer,0)  + NVL (VlContDiferAnt,0) " + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDesc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DataInicioAnterior = MDataPri(MDataAnt(DataInicio))
        DataTerminoAnterior = MDataUlt(MDataAnt(DataInicio))
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDescEfd)AS Total FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicioAnterior) + " AND    " + MSqlDat(DataTerminoAnterior) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlContPer)AS VlContPer FROM   LivSpedPisCofinsM210" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblCons("VlContPer")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContNcPer=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlRetNc=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlrDedPis)AS Total FROM   LivSpedPisCofinsF700" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    IndNatDed='0'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlOutDedNc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(VlOutDedNc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContCumPer=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlRetCum=VlTotContCumPer-VlRetCum-VlOutDedCum" + "," + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlContCumRec=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Else
        '************************************************************************************************************************
        DoEvents
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM220" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM210.List(ListaM210.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjReduc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM220" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqPis=" + MSqlNum(Mid(ListaM210.List(ListaM210.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjAcres = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
        SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(Total)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqPis>0" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlRecBrt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlRecBrt=" + MSqlNum(VlRecBrt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(BasePis)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        If Mid(ListaM210.List(ListaM210.ListIndex), 3, 2) = "01" Then
            SQL = SQL + " AND    AliqPis>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlBcCont = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlBcCont=" + MSqlNum(VlBcCont) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       'SQL = " SELECT SUM(Pis)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
       'SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
       'SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
       'SQL = SQL + " AND    CstPis<50" + Chr(13)
       'Set TblCons = AbreTabela.SqlSELECT(SQL)
       'VlContApur = TblCons("Total")
       'Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ROUND((NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReducBcPis,0)) * AliqPis/100,2)" + Chr(13)
        SQL = SQL + " FROM LivSpedPisCofinsM210" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContApur = MVal(TblCons(0))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlContApur=" + MSqlNum(VlContApur) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET " + Chr(13)
        SQL = SQL + " VlConTpEr=NVL(VlContaPur,0)+NVL(VlAjusAcres,0)-NVL(VlAjusReduc,0)-NVL(VlContDifer,0)+NVL(VlContDiferant,0)" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDesc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DataInicioAnterior = MDataPri(MDataAnt(DataInicio))
        DataTerminoAnterior = MDataUlt(MDataAnt(DataInicio))
   '    '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDescEfd)AS Total FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicioAnterior) + " AND    " + MSqlDat(DataTerminoAnterior) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        VlContPer = 0
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContNcPer=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlRetNc=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlrDedPis)AS Total FROM   LivSpedPisCofinsF700" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    IndNatDed='0'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlOutDedNc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(VlOutDedNc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT VlContPer FROM   LivSpedPisCofinsM210" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM210) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM210.List(ListaM210.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblCons("VlContPer")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContCumPer=" + MSqlNum(VlContPer) + "," + Chr(13)
        SQL = SQL + " VlRetCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlContCumRec=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DoEvents
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
End Sub

Private Sub TxtM220_GotFocus(Index As Integer)
    If Index = 0 Then
        ClickOk = False
    End If
    If Index = 2 Or Index = 6 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtM220(Index).SelStart = 0
    TxtM220(Index).SelLength = Len(TxtM220(Index))
    TxtM220(Index).BackColor = &H80000016
End Sub
Private Sub TxtM220_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM220(2) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM220(2)
            FrmGridLivSpedPisCofinsAjusTPisCof.Show
        End If
    End If
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM220(6) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM220(6)
            FrmGridContSpedEcfPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtM220_KeyPress(Index As Integer, KeyAscii As Integer)
    If TxtM220(Index).Enabled = False Then Exit Sub
    If ListaM210.ListIndex < 0 Then
        KeyAscii = 0
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM210.SetFocus
        Exit Sub
    End If
    If ListaM200.ListCount = 0 Then
        KeyAscii = 0
        MsgBox "Faça a Apuração", vbExclamation, "Atenção !!!"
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
End Sub
Private Sub TxtM220_LostFocus(Index As Integer)
    MensStatusBar ""
    TxtM220(Index).BackColor = &H80000005
    If TxtM220(Index) = "" Then Exit Sub
    If Index = 0 Then
        TxtM220(Index) = PFormat(TxtM220(Index), "#")
        If Not (TxtM220(Index) = "0" Or TxtM220(Index) = "1") Then
            TxtM220(Index).SetFocus
            Exit Sub
        End If
    End If
    If Index = 1 Then TxtM220(Index) = PFormat(TxtM220(Index), "99999999#,##")
    If Index = 2 Then
        If TxtM220(Index) = "" Then Exit Sub
        TxtM220(Index) = Trim(TxtM220(Index))
        SQL = " SELECT * FROM   LivSpedPisCofinsAjusTPisCof WHERE  Codigo=" + MSqlStr(TxtM220(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM220(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "AJUSTE"
            TxtM220(Index + 1).SelStart = 0
            TxtM220(Index + 1).SelLength = Len(TxtM220(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 3 Then
        If TxtM220(Index) = "" Then Exit Sub
        If TxtM220(Index) >= "50" Then
            MsgBox "Cst Invalido", vbExclamation, "Atenção !!!"
            TxtM220(Index).SetFocus
            Exit Sub
        End If
        SQL = " SELECT * FROM   LivSTributariaPisCofins WHERE  Codigo=" + MSqlStr(TxtM220(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM220(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "CST"
            TxtM220(Index + 1).SelStart = 0
            TxtM220(Index + 1).SelLength = Len(TxtM220(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 4 Then TxtM220(Index) = PFormat(TxtM220(Index), "######")
    If Index = 6 Then
        If TxtM220(Index) = "" Then Exit Sub
        TxtM220(Index) = Trim(TxtM220(Index))
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM220(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM220(Index).SetFocus
        Else
            Lbl220Des(Index) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdOkM220_Click()
    '****************************************************************************************************************************
    If TxtM220(0) = "" Then TxtM220(0).SetFocus: Exit Sub
    If TxtM220(1) = "" Then TxtM220(1).SetFocus: Exit Sub
    If TxtM220(2) = "" Then TxtM220(2).SetFocus: Exit Sub
    If TxtM220(3) = "" Then TxtM220(3).SetFocus: Exit Sub
    If TxtM220(4) = "" Then TxtM220(4).SetFocus: Exit Sub
    If TxtM220(5) = "" Then TxtM220(5).SetFocus: Exit Sub
    If TxtM220(6) = "" Then TxtM220(6).SetFocus: Exit Sub
    If TxtM220(8) = "" Then TxtM220(8).SetFocus: Exit Sub
    If TxtM220(9) = "" Then TxtM220(9).SetFocus: Exit Sub
    If TxtM220(7) = "" Then TxtM220(7).SetFocus: Exit Sub
    '****************************************************************************************************************************
    Ms = "  " + TxtM220(0) + "   "
    Ms = Ms + PFormat(TxtM220(1), "9999999#,##") + "  "
    Ms = Ms + MLeftSt(TxtM220(2), 2) + "   "
    Ms = Ms + MLeftSt(TxtM220(3), 2) + " "
    Ms = Ms + MLeftSt(TxtM220(4), 6) + " "
    Ms = Ms + MLeftSt(TxtM220(5), 60) + " "
    Ms = Ms + MLeftSt(TxtM220(6), 19) + " "
    Ms = Ms + MLeftSt(TxtM220(7), 100) + " "
    Ms = Ms + MLeftSt(TxtM220(8), 20) + " "
    Ms = Ms + MLeftSt(TxtM220(9), 50) + " "
    '****************************************************************************************************************************
    MsReplicar = Ms
    '****************************************************************************************************************************
    For A = 0 To ListaM220.ListCount - 1
        If Trim(ListaM220.List(A)) = Trim(Ms) Then
            ListaM220.ListIndex = A
            CmdOkM220.Enabled = False
            If DigitouM220 = True Then GoTo 1000
            For ALoop = 0 To 9
                TxtM220(ALoop) = ""
            Next ALoop
            Lbl220Des(6) = ""
            '********************************************************************************************************************
            ListaM220.ListIndex = -1
            '********************************************************************************************************************
            ListaM210.SetFocus
            '********************************************************************************************************************
            GoTo 1000
        End If
    Next A
    '****************************************************************************************************************************
    DigitouM220 = True
    GravouM220 = False
    '****************************************************************************************************************************
    ListaM220.AddItem (Ms)
    '****************************************************************************************************************************
    ListaM220.ListIndex = ListaM220.ListCount - 1
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    CmdOkM220.Enabled = False
    For ALoop = 0 To 9
        TxtM220(0).Enabled = False
    Next ALoop
    CmdGravarM220.Enabled = True
    '****************************************************************************************************************************
    CmdGravarM220.SetFocus
End Sub
Private Sub CmdGravarM220_Click()
    '****************************************************************************************************************************
    GravouM220 = True
    DigitouM220 = False
    '****************************************************************************************************************************
    Gravar220
    '****************************************************************************************************************************
    CmdGravarM220.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Replicar para Cofins ???", vbQuestion + vbYesNo, "Atenção!")
    '****************************************************************************************************************************
    If Msg = vbYes Then
        '************************************************************************************************************************
        For ALoop = 0 To ListaM600.ListCount - 1
           If Left(ListaM200.List(LstIndexM200), 10) = Left(ListaM600.List(ALoop), 10) Then
              ListaM600.ListIndex = ALoop
              GoTo 1000
           End If
        Next ALoop
        MsgBox "Não é possivel Replicar", vbExclamation, "Atenção !!!"
       Exit Sub
       '************************************************************************************************************************
1000
       '************************************************************************************************************************
       For ALoop = 0 To ListaM610.ListCount - 1
           If Mid(ListaM210.List(LstIndexM210), 5, 2) = Mid(ListaM610.List(ALoop), 5, 2) Then
              ListaM610.ListIndex = ALoop
              GoTo 2000
           End If
       Next ALoop
       MsgBox "Não é possivel Replicar", vbExclamation, "Atenção !!!"
       Exit Sub
       '************************************************************************************************************************
2000
       '************************************************************************************************************************
        Ms = MsReplicar
        ListaM620.AddItem (Ms)
        ListaM620.ListIndex = ListaM620.ListCount - 1
        Replicado = True
        TabNavegacao.Tab = 3
        '************************************************************************************************************************
        CmdOkM620.Enabled = False
        CmdGravarM620.Enabled = True
        '************************************************************************************************************************
        CmdGravarM620.SetFocus
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM220(ALoop) = ""
    Next ALoop
    '****************************************************************************************************************************
End Sub
Private Sub CmdGravarM220_LostFocus()
    If GravouM220 = False Then
        '************************************************************************************************************************
        TxtM220(0) = ""
        TxtM220(1) = ""
        TxtM220(2) = ""
        TxtM220(3) = ""
        TxtM220(4) = ""
        TxtM220(5) = ""
        TxtM220(6) = ""
        TxtM220(7) = ""
        TxtM220(8) = ""
        TxtM220(9) = ""
        Lbl220Des(6) = ""
        '************************************************************************************************************************
        ListaM220.RemoveItem (ListaM220.ListCount - 1)
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
'************************************************* M500 *************************************************************************
'********************************************************************************************************************************
Private Sub CarregaListaM500()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM500 = "REGISTRO CODCRED INDCRE V.COFINS   ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
    ListaM500.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,CodCred,IndCredOri,VlBcCofins,AliqCofins,VlCred,VlAjusAcres,VlAjusReduc,SldCred" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + " "
            Ms = Ms + MLeftSt(TblCons("CodCred"), 3) + "     "
            Ms = Ms + MLeftSt(TblCons("IndCredOri"), 1) + " "
            Ms = Ms + PFormat(TblCons("VlBcCofins"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("AliqCofins"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlCred"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusAcres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("SldCred"), "9999999#,##") + " "
            ListaM500.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If (ListaM500.ListCount <= 0) Then
        Exit Sub
    End If
    ListaM500.ListIndex = 0
    ListaM500.TopIndex = 0
End Sub
Private Sub ListaM500_Click()
    CmdOkM510.Enabled = False
    CmdGravarM510.Enabled = False
    For ALoop = 0 To 9
        TxtM510(ALoop).Enabled = False
    Next ALoop
    For ALoop = 0 To 9
        TxtM510(ALoop) = ""
    Next ALoop
    Lbl510Des(6) = ""
    CarregaListaM505
End Sub
Private Sub ListaM505_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaM505_Click
    End If
End Sub
Private Sub ListaM505_Click()
    Regs = Left(ListaM500.List(ListaM500.ListIndex), 10)
    NatBcCred = Mid(ListaM505.List(ListaM505.ListIndex), 5, 2)
    CarregaListaM510
    ClickOk = False
    CmdOkM510.Enabled = True
    CmdGravarM510.Enabled = False
    For ALoop = 0 To 9
        TxtM510(ALoop).Enabled = True
    Next ALoop
    TxtM510(0).SetFocus
End Sub
Private Sub CarregaListaM505()
    LblM505 = "NATBCCRED CSTCOFINS   VLBCCOFINSTOT       VLBCCOFINSNC         VLBCCOFINS"
    ListaM505.Clear
    ListaM110.Clear
    '****************************************************************************************************************************
    SQL = " SELECT NatBcCred,CstCofins,VlBcCofinsTot,VlBcCofinsNc,VlBcCofins" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    SQL = SQL + " ORDER BY NatBcCred"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "    " + MLeftSt(TblCons("NatBcCred"), 2) + "        "
            Ms = Ms + MLeftSt(TblCons("CstCofins"), 2) + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofinsTot"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofinsNc"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofins"), "9999999#,##") + "        "
            ListaM505.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM505.ListIndex = -1
    ListaM505.TopIndex = 0
End Sub
Private Sub CalcularM510()
    If Not TabelaExiste(TabLivSpedPisCofinsApur) Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlAjReduc = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlAjAcres = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
    SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " IndDescCred=" + MSqlStr(0) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " VlCredDisp=VlCred+VlAjusAcres-VlAjusReduc-VlCredDif" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " VlCredDesc=VlCredDisp" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " SldCred=VlCredDisp-VlCredDesc" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlTotCredDesc = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    CalculoAjusteM500
    '****************************************************************************************************************************
    CarregaListaM500
    '****************************************************************************************************************************
End Sub
Private Sub CarregaListaM510()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM510(0) = ""
    TxtM510(1) = ""
    TxtM510(2) = ""
    TxtM510(3) = ""
    TxtM510(4) = ""
    TxtM510(5) = ""
    TxtM510(6) = ""
    TxtM510(7) = ""
    TxtM510(8) = ""
    TxtM510(9) = ""
    Lbl510Des(6) = ""
    '****************************************************************************************************************************
    LblM510 = "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
    ListaM510.Clear
    '****************************************************************************************************************************
    DigitouM510 = False
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    NatBcCred=" + MSqlStr(NatBcCred) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("CstCofins"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60) + " "
            Ms = Ms + MLeftSt(TblCons("Cod_Cta"), 19) + " "
            Ms = Ms + MLeftSt(TblCons("Info_Compl"), 100) + " "
            Ms = Ms + MLeftSt(TblCons("ContaContabil"), 20) + " "
            Ms = Ms + MLeftSt(TblCons("ContaDescricao"), 50) + " "
            ListaM510.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM510.ListIndex = -1
    ListaM510.TopIndex = 0
End Sub
Private Sub ListaM510_Click()
    If ListaM505.ListIndex < 0 And ClickOk = False Then
        ClickOk = True
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM510.ListIndex = -1
        ListaM505.SetFocus
        Exit Sub
    End If
    TxtM510(0) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 3, 1))
    TxtM510(1) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 6, 12))
    TxtM510(2) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 20, 2))
    TxtM510(3) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 25, 2))
    TxtM510(4) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 28, 6))
    TxtM510(5) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 35, 60))
    TxtM510(6) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 96, 19))
    TxtM510(7) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 116, 100))
    TxtM510(8) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 216, 20))
    TxtM510(9) = Trim(Mid(ListaM510.List(ListaM510.ListIndex), 236, 50))
    If TxtM510(6) <> "" Then
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM510(6)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Lbl510Des(6) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
    CmdOkM510.Enabled = True
    CmdGravarM510.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM510(0).Enabled = True
    Next ALoop
    '****************************************************************************************************************************
    TxtM510(0).SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub ListaM510_DblClick()
    '****************************************************************************************************************************
    TxtM510(0) = ""
    TxtM510(1) = ""
    TxtM510(2) = ""
    TxtM510(3) = ""
    TxtM510(4) = ""
    TxtM510(5) = ""
    TxtM510(6) = ""
    TxtM510(7) = ""
    TxtM510(8) = ""
    TxtM510(9) = ""
    Lbl510Des(6) = ""
    '****************************************************************************************************************************
    CmdOkM510.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Excluir o Lançamento ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbNo Then Exit Sub
    '****************************************************************************************************************************
    ListaM510.RemoveItem (ListaM510.ListIndex)
    '****************************************************************************************************************************
    Gravar510
    '****************************************************************************************************************************
    CmdOkM510.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub Gravar510()
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM510(0) = ""
    TxtM510(1) = ""
    TxtM510(2) = ""
    TxtM510(3) = ""
    TxtM510(4) = ""
    TxtM510(5) = ""
    TxtM510(6) = ""
    TxtM510(7) = ""
    TxtM510(8) = ""
    TxtM510(9) = ""
    Lbl510Des(6) = ""
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    NatBcCred=" + MSqlStr(NatBcCred) + Chr(13)
    SQL = SQL + " AND    CodCred=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND    IndCredOri=" + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    For A = 0 To ListaM510.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM510(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " NatBcCred," + Chr(13)
        SQL = SQL + " CodCred," + Chr(13)
        SQL = SQL + " IndCredOri," + Chr(13)
        SQL = SQL + " AliqCofins," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " CstCofins," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " Cod_Cta," + Chr(13)
        SQL = SQL + " ContaContabil," + Chr(13)
        SQL = SQL + " ContaDescricao," + Chr(13)
        SQL = SQL + " Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + "," + Chr(13)                                                            'Registro
        SQL = SQL + MSqlStr(EmpresaConsolidada) + "," + Chr(13)                                                                                       'Empresa
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'Data
        SQL = SQL + MSqlStr(NatBcCred) + "," + Chr(13)                                                                                                'NatbcCred
        SQL = SQL + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + "," + Chr(13)                                                          'CodCred
        SQL = SQL + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + "," + Chr(13)                                                          'IndCredOri
        SQL = SQL + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + "," + Chr(13)                                                          'AliqCofins
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 3, 1)) + "," + Chr(13)                                                                             'IndAj
        SQL = SQL + MSqlNum(Mid(ListaM510.List(A), 6, 12)) + "," + Chr(13)                                                                            'VlAj
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 20, 2))) + "," + Chr(13)                                                                      'CodAj
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 25, 2)) + "," + Chr(13)                                                                            'CstCofins
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 28, 6)) + "," + Chr(13)                                                                            'NumDoc
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 35, 60))) + "," + Chr(13)                                                                     'DescrAj
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'DtRef
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 96, 19))) + "," + Chr(13)                                                                     'Cod_Cta
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 216, 20))) + "," + Chr(13)                                                                    'ContaContabil
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 236, 50))) + "," + Chr(13)                                                                    'ContaDescricao
        SQL = SQL + MSqlStr(Trim(Mid(ListaM510.List(A), 116, 100))) + ")" + Chr(13)                                                                   'Info_Compl
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    CalcularM510
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub CalculoAjusteM500()
        Exit Sub
        SQL = " SELECT CodCred,SUM(VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " GROUP BY CodCred" + Chr(13)
        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1500.EOF) Then
           TblCons1500.MoveFirst
           While Not (TblCons1500.EOF)
                '****************************************************************************************************************
                VLCREDDESCEFD = MVal(TblCons1500("VlCredDescEfd"))
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                SQL = SQL + " VlCredDesc = " + MSqlNum(VLCREDDESCEFD) + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1500("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                SQL = SQL + " SldCred = VlCredDisp - VlCredDesc" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1500("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                SQL = SQL + " IndDescCred = DECODE (NVL(SldCred,0),0,'0','1')" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaConsolidada) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1500("CodCred"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                TblCons1500.MoveNext
                '****************************************************************************************************************
           Wend
        End If
        Set TblCons1500 = Nothing
End Sub
'********************************************************************************************************************************
Private Sub TxtM510_GotFocus(Index As Integer)
    If Index = 0 Then
        ClickOk = False
    End If
    If Index = 2 Or Index = 6 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtM510(Index).SelStart = 0
    TxtM510(Index).SelLength = Len(TxtM510(Index))
    TxtM510(Index).BackColor = &H80000016
End Sub
Private Sub TxtM510_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM510(2) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM510(2)
            FrmGridLivSpedPisCofinsAjusTPisCof.Show
        End If
    End If
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM510(6) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM510(6)
            FrmGridContSpedEcfPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtM510_KeyPress(Index As Integer, KeyAscii As Integer)
    If TxtM510(Index).Enabled = False Then Exit Sub
    If ListaM505.ListIndex < 0 Then
        KeyAscii = 0
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM505.SetFocus
        Exit Sub
    End If
    If ListaM500.ListCount = 0 Then
        KeyAscii = 0
        MsgBox "Faça a Apuração", vbExclamation, "Atenção !!!"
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
End Sub
Private Sub TxtM510_LostFocus(Index As Integer)
    MensStatusBar ""
    TxtM510(Index).BackColor = &H80000005
    If TxtM510(Index) = "" Then Exit Sub
    If Index = 0 Then
        TxtM510(Index) = PFormat(TxtM510(Index), "#")
        If Not (TxtM510(Index) = "0" Or TxtM510(Index) = "1") Then
            TxtM510(Index).SetFocus
            Exit Sub
        End If
    End If
    If Index = 1 Then TxtM510(Index) = PFormat(TxtM510(Index), "99999999#,##")
    If Index = 2 Then
        If TxtM510(Index) = "" Then Exit Sub
        TxtM510(Index) = Trim(TxtM510(Index))
        SQL = " SELECT * FROM   LivSpedPisCofinsAjusTPisCof WHERE  Codigo=" + MSqlStr(TxtM510(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM510(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "AJUSTE"
            TxtM510(Index + 1).SelStart = 0
            TxtM510(Index + 1).SelLength = Len(TxtM510(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 3 Then
        If TxtM510(Index) = "" Then Exit Sub
        If TxtM510(Index) < "50" Then
            MsgBox "Cst Invalido", vbExclamation, "Atenção !!!"
            TxtM510(Index).SetFocus
            Exit Sub
        End If
        SQL = " SELECT * FROM   LivSTributariaPisCofins WHERE  Codigo=" + MSqlStr(TxtM510(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM510(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "CST"
            TxtM510(Index + 1).SelStart = 0
            TxtM510(Index + 1).SelLength = Len(TxtM510(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 4 Then TxtM510(Index) = PFormat(TxtM510(Index), "######")
    If Index = 6 Then
        If TxtM510(Index) = "" Then Exit Sub
        TxtM510(Index) = Trim(TxtM510(Index))
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM510(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM510(Index).SetFocus
        Else
            Lbl510Des(Index) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdOkM510_Click()
    '****************************************************************************************************************************
    If TxtM510(0) = "" Then TxtM510(0).SetFocus: Exit Sub
    If TxtM510(1) = "" Then TxtM510(1).SetFocus: Exit Sub
    If TxtM510(2) = "" Then TxtM510(2).SetFocus: Exit Sub
    If TxtM510(3) = "" Then TxtM510(3).SetFocus: Exit Sub
    If TxtM510(4) = "" Then TxtM510(4).SetFocus: Exit Sub
    If TxtM510(5) = "" Then TxtM510(5).SetFocus: Exit Sub
    If TxtM510(6) = "" Then TxtM510(6).SetFocus: Exit Sub
    If TxtM510(8) = "" Then TxtM510(8).SetFocus: Exit Sub
    If TxtM510(9) = "" Then TxtM510(9).SetFocus: Exit Sub
    If TxtM510(7) = "" Then TxtM510(7).SetFocus: Exit Sub
    '****************************************************************************************************************************
    Ms = "  " + TxtM510(0) + "   "
    Ms = Ms + PFormat(TxtM510(1), "9999999#,##") + "  "
    Ms = Ms + MLeftSt(TxtM510(2), 2) + "   "
    Ms = Ms + MLeftSt(TxtM510(3), 2) + " "
    Ms = Ms + MLeftSt(TxtM510(4), 6) + " "
    Ms = Ms + MLeftSt(TxtM510(5), 60) + " "
    Ms = Ms + MLeftSt(TxtM510(6), 19) + " "
    Ms = Ms + MLeftSt(TxtM510(7), 100) + " "
    Ms = Ms + MLeftSt(TxtM510(8), 20) + " "
    Ms = Ms + MLeftSt(TxtM510(9), 50) + " "
    '****************************************************************************************************************************
    For A = 0 To ListaM510.ListCount - 1
        If Trim(ListaM510.List(A)) = Trim(Ms) Then
            ListaM510.ListIndex = A
            CmdOkM510.Enabled = False
            If DigitouM510 = True Then GoTo 1000
            For ALoop = 0 To 9
                TxtM510(ALoop) = ""
            Next ALoop
            Lbl510Des(6) = ""
            '********************************************************************************************************************
            ListaM510.ListIndex = -1
            '********************************************************************************************************************
            ListaM505.SetFocus
            '********************************************************************************************************************
            GoTo 1000
        End If
    Next A
    '****************************************************************************************************************************
    DigitouM510 = True
    GravouM510 = False
    '****************************************************************************************************************************
    ListaM510.AddItem (Ms)
    '****************************************************************************************************************************
    ListaM510.ListIndex = ListaM510.ListCount - 1
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    CmdOkM510.Enabled = False
    For ALoop = 0 To 9
        TxtM510(0).Enabled = False
    Next ALoop
    CmdGravarM510.Enabled = True
    '****************************************************************************************************************************
    CmdGravarM510.SetFocus
End Sub
Private Sub CmdGravarM510_Click()
    '****************************************************************************************************************************
    GravouM510 = True
    DigitouM510 = False
    '****************************************************************************************************************************
    Gravar510
    '****************************************************************************************************************************
    CmdGravarM510.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM510(ALoop) = ""
    Next ALoop
    '****************************************************************************************************************************
End Sub
Private Sub CmdGravarM510_LostFocus()
    If GravouM510 = False Then
        '************************************************************************************************************************
        TxtM510(0) = ""
        TxtM510(1) = ""
        TxtM510(2) = ""
        TxtM510(3) = ""
        TxtM510(4) = ""
        TxtM510(5) = ""
        TxtM510(6) = ""
        TxtM510(7) = ""
        TxtM510(8) = ""
        TxtM510(9) = ""
        Lbl510Des(6) = ""
        '************************************************************************************************************************
        ListaM510.RemoveItem (ListaM510.ListCount - 1)
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
'************************************************* M600 *************************************************************************
'********************************************************************************************************************************
Private Sub CarregaListaM600()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM600 = "REGISTRO VLTOTCONTNCPER VLTOTCREDDESC VLTOTCREDDESCANT VLTOTCONTNCDEV VLTOTCONTREC"
    ListaM600.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,VlTotContNcPer,VlTotCredDesc,VlTotCredDescAnt,VlTotContNcDev,VlTotContRec" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContNcPer"), "9999999#,##") + "   "
            Ms = Ms + PFormat(TblCons("VlTotCredDesc"), "9999999#,##") + "      "
            Ms = Ms + PFormat(TblCons("VlTotCredDescAnt"), "9999999#,##") + "    "
            Ms = Ms + PFormat(TblCons("VlTotContNcDev"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContRec"), "9999999#,##") + "   "
            ListaM600.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If (ListaM600.ListCount <= 0) Then
        Exit Sub
    End If
    ListaM600.ListIndex = 0
    ListaM600.TopIndex = 0
End Sub
Private Sub ListaM600_Click()
    CmdOkM620.Enabled = False
    CmdGravarM620.Enabled = False
    For ALoop = 0 To 9
        TxtM620(ALoop).Enabled = False
    Next ALoop
    For ALoop = 0 To 9
        TxtM620(ALoop) = ""
    Next ALoop
    Lbl620Des(6) = ""
    CarregaListaM610
End Sub
Private Sub ListaM610_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaM610_Click
    End If
End Sub
Private Sub ListaM610_Click()
    Regs = Left(ListaM600.List(ListaM600.ListIndex), 10)
    CodCont = Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)
    CarregaListaM620
    ClickOk = False
    CmdOkM620.Enabled = True
    CmdGravarM620.Enabled = False
    For ALoop = 0 To 9
        TxtM620(ALoop).Enabled = True
    Next ALoop
    TxtM620(0).SetFocus
End Sub
Private Sub CarregaListaM610()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    LblM610 = "CODCONT   VLRECBRT    VLBCCONT ALIQTA   VLCONTAPUR VLAJUSACRES VLAJUSREDUC   VLCONTPER"
    ListaM610.Clear
    ListaM620.Clear
    '****************************************************************************************************************************
    DigitouM620 = False
    '****************************************************************************************************************************
    SQL = " SELECT CodCont,VlRecBrt,VlBcCont,AliqCofins,VlContApur,VlAjusACres,VlAjusReduc,VlContPer" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM610" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY CodCont" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("CodCont"), 2) + "   "
            Ms = Ms + PFormat(TblCons("VlRecBrt"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlBcCont"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("AliqCofins"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlContApur"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusACres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlContPer"), "9999999#,##") + " "
            ListaM610.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM610.ListIndex = -1
    ListaM610.TopIndex = 0
End Sub
Private Sub CarregaListaM620()
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM620(0) = ""
    TxtM620(1) = ""
    TxtM620(2) = ""
    TxtM620(3) = ""
    TxtM620(4) = ""
    TxtM620(5) = ""
    TxtM620(6) = ""
    TxtM620(7) = ""
    TxtM620(8) = ""
    TxtM620(9) = ""
    Lbl620Des(6) = ""
    '****************************************************************************************************************************
    LblM620 = "INDAJ       VALOR CODAJ CST NUMDOC DESCRIÇÃO"
    ListaM620.Clear
    '****************************************************************************************************************************
    DigitouM620 = False
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont=" + MSqlStr(CodCont) + Chr(13)
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("CstCofins"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60) + " "
            Ms = Ms + MLeftSt(TblCons("Cod_Cta"), 19) + " "
            Ms = Ms + MLeftSt(TblCons("Info_Compl"), 100) + " "
            Ms = Ms + MLeftSt(TblCons("ContaContabil"), 20) + " "
            Ms = Ms + MLeftSt(TblCons("ContaDescricao"), 50) + " "
            ListaM620.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM620.ListIndex = -1
    ListaM620.TopIndex = 0
End Sub
Private Sub ListaM620_Click()
    If ListaM610.ListIndex < 0 And ClickOk = False Then
        ClickOk = True
        MsgBox "Selecione uma Conta Referêncial", vbExclamation, "Atenção !!!"
        ListaM620.ListIndex = -1
        ListaM610.SetFocus
        Exit Sub
    End If
    TxtM620(0) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 3, 1))
    TxtM620(1) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 6, 12))
    TxtM620(2) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 20, 2))
    TxtM620(3) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 25, 2))
    TxtM620(4) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 28, 6))
    TxtM620(5) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 35, 60))
    TxtM620(6) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 96, 19))
    TxtM620(7) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 116, 100))
    TxtM620(8) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 216, 20))
    TxtM620(9) = Trim(Mid(ListaM620.List(ListaM620.ListIndex), 236, 50))
    If TxtM620(6) <> "" Then
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM620(6)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Lbl620Des(6) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
    CmdOkM620.Enabled = True
    CmdGravarM620.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM620(0).Enabled = True
    Next ALoop
    '****************************************************************************************************************************
    TxtM620(0).SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub ListaM620_DblClick()
    '****************************************************************************************************************************
    TxtM620(0) = ""
    TxtM620(1) = ""
    TxtM620(2) = ""
    TxtM620(3) = ""
    TxtM620(4) = ""
    TxtM620(5) = ""
    TxtM620(6) = ""
    TxtM620(7) = ""
    TxtM620(8) = ""
    TxtM620(9) = ""
    Lbl620Des(6) = ""
    '****************************************************************************************************************************
    CmdOkM620.Enabled = False
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja Excluir o Lançamento ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbNo Then Exit Sub
    '****************************************************************************************************************************
    ListaM620.RemoveItem (ListaM620.ListIndex)
    '****************************************************************************************************************************
    Gravar620
    '****************************************************************************************************************************
    CmdOkM620.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub Gravar620()
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    TxtM620(0) = ""
    TxtM620(1) = ""
    TxtM620(2) = ""
    TxtM620(3) = ""
    TxtM620(4) = ""
    TxtM620(5) = ""
    TxtM620(6) = ""
    TxtM620(7) = ""
    TxtM620(8) = ""
    TxtM620(9) = ""
    Lbl620Des(6) = ""
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont=" + MSqlStr(CodCont) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    For A = 0 To ListaM620.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM620(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " CodCont," + Chr(13)
        SQL = SQL + " AliqCofins," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " CstCofins," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " Cod_Cta," + Chr(13)
        SQL = SQL + " ContaContabil," + Chr(13)
        SQL = SQL + " ContaDescricao," + Chr(13)
        SQL = SQL + " Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + "," + Chr(13)                                                            'Registro
        SQL = SQL + MSqlStr(EmpresaConsolidada) + "," + Chr(13)                                                                                       'Empresa
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'Data
        SQL = SQL + MSqlStr(CodCont) + "," + Chr(13)                                                                                                  'CodCont
        SQL = SQL + MSqlNum(Mid(ListaM610.List(ListaM600.ListIndex), 32, 6)) + "," + Chr(13)                                                          'AliqCofins
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 3, 1)) + "," + Chr(13)                                                                             'IndAj
        SQL = SQL + MSqlNum(Mid(ListaM620.List(A), 6, 12)) + "," + Chr(13)                                                                            'VlAj
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 20, 2))) + "," + Chr(13)                                                                      'CodAj
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 25, 2)) + "," + Chr(13)                                                                            'CstCofins
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 28, 6)) + "," + Chr(13)                                                                            'NumDoc
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 35, 60))) + "," + Chr(13)                                                                     'DescrAj
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)                                                                                              'DtRef
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 96, 19))) + "," + Chr(13)                                                                     'Cod_Cta
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 216, 20))) + "," + Chr(13)                                                                    'ContaContabil
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 236, 50))) + "," + Chr(13)                                                                    'ContaDescricao
        SQL = SQL + MSqlStr(Trim(Mid(ListaM620.List(A), 116, 100))) + ")" + Chr(13)                                                                   'Info_Compl
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    CalcularM610
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
End Sub
Private Sub CalcularM610()
    If Not TabelaExiste(TabLivSpedPisCofinsApur) Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    If Presumido = False Then
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM620" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM610.List(ListaM610.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjReduc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM620" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM610.List(ListaM610.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjAcres = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
        SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(Total)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    CstCofins<50" + Chr(13)
        If Mid(ListaM610.List(ListaM610.ListIndex), 3, 2) = "01" Then
            SQL = SQL + " AND    AliqCofins>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlRecBrt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlRecBrt=" + MSqlNum(VlRecBrt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(BaseCofins)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    CstCofins<50" + Chr(13)
        If Mid(ListaM610.List(ListaM610.ListIndex), 3, 2) = "01" Then
            SQL = SQL + "AND    aliqcofins>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlBcCont = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlBcCont=" + MSqlNum(VlBcCont) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       'SQL = " SELECT SUM(Cofins)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
       'SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
       'SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
       'SQL = SQL + " AND    CstCofins<50" + Chr(13)
       'Set TblCons = AbreTabela.SqlSELECT(SQL)
       'VlContApur = TblCons("Total")
       'Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ROUND((NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReducBcCofins,0)) * AliqCofins/100,2)" + Chr(13)
        SQL = SQL + " FROM LivSpedPisCofinsM610" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContApur = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlContApur=" + MSqlNum(VlContApur) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlContPer = NVL (VlContApur,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReduc,0) - NVL (VlContDifer,0)  + NVL (VlContDiferAnt,0) " + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDesc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DataInicioAnterior = MDataPri(MDataAnt(DataInicio))
        DataTerminoAnterior = MDataUlt(MDataAnt(DataInicio))
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDescEfd)AS Total FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicioAnterior) + " AND    " + MSqlDat(DataTerminoAnterior) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlContPer)AS VlContPer FROM   LivSpedPisCofinsM610" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblCons("VlContPer")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContNcPer=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlRetNc=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlrDedCofins)AS Total FROM   LivSpedPisCofinsF700" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    IndNatDed='0'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlOutDedNc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(VlOutDedNc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContCumPer=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlRetCum=VlTotContCumPer-VlRetCum-VlOutDedCum" + "," + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlContCumRec=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Else
        '************************************************************************************************************************
        DoEvents
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM620" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM610.List(ListaM610.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("0") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjReduc = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlAj)AS Total FROM   LivSpedPisCofinsM620" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqCofins=" + MSqlNum(Mid(ListaM610.List(ListaM610.ListIndex), 32, 6)) + Chr(13)
        SQL = SQL + " AND    IndAj=" + MSqlStr("1") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlAjAcres = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlAjusReduc=" + MSqlNum(VlAjReduc) + "," + Chr(13)
        SQL = SQL + " VlAjusAcres=" + MSqlNum(VlAjAcres) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(Total)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        SQL = SQL + " AND    AliqCofins>0" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlRecBrt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlRecBrt=" + MSqlNum(VlRecBrt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(BaseCofins)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        If Mid(ListaM610.List(ListaM610.ListIndex), 3, 2) = "01" Then
            SQL = SQL + "AND    AliqCofins>0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlBcCont = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlBcCont=" + MSqlNum(VlBcCont) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       'SQL = " SELECT SUM(Cofins)AS Total FROM   " + TabLivSpedPisCofinsApur + "" + Chr(13)
       'SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
       'SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
       'SQL = SQL + " AND    CstCofins<50" + Chr(13)
       'Set TblCons = AbreTabela.SqlSELECT(SQL)
       'VlContApur = TblCons("Total")
       'Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " ROUND((NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) - NVL (VlAjusReducBcCofins,0)) * AliqCofins/100,2)" + Chr(13)
        SQL = SQL + " FROM LivSpedPisCofinsM610" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContApur = MVal(TblCons(0))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlContApur=" + MSqlNum(VlContApur) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
        SQL = SQL + " VlContPer=nvl(VlContApur,0)+nvl(VlAjusAcres,0)-nvl(VlAjusReduc,0)-nvl(VlContDifer,0)+nvl(VlContDiferAnt,0)" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
        SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDesc)AS Total FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDesc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDesc=" + MSqlNum(VlTotCredDesc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DataInicioAnterior = MDataPri(MDataAnt(DataInicio))
        DataTerminoAnterior = MDataUlt(MDataAnt(DataInicio))
   '    '************************************************************************************************************************
        SQL = " SELECT SUM(VlCredDescEfd)AS Total FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicioAnterior) + " AND    " + MSqlDat(DataTerminoAnterior) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblCons("Total"))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        VlContPer = 0
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContNcPer=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt=" + MSqlNum(VlTotCredDescAnt) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev=VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlRetNc=" + MSqlNum(0) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT SUM(VlrDedCofins)AS Total FROM   LivSpedPisCofinsF700" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    IndNatDed='0'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlOutDedNc = TblCons("Total")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(VlOutDedNc) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT VlContPer FROM   LivSpedPisCofinsM610" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
       'SQL = SQL + " AND    Registro=" + MSqlStr(RegsM610) + Chr(13)
       'SQL = SQL + " AND    CodCont=" + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblCons("VlContPer")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContCumPer=" + MSqlNum(VlContPer) + "," + Chr(13)
        SQL = SQL + " VlRetCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " VlContCumRec=" + MSqlNum(VlContPer) + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpresaConsolidada) + Chr(13)
        SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Registro=" + MSqlStr(Regs) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        DoEvents
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
End Sub

Private Sub TxtM620_GotFocus(Index As Integer)
    If Index = 0 Then
        ClickOk = False
    End If
    If Index = 2 Or Index = 6 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtM620(Index).SelStart = 0
    TxtM620(Index).SelLength = Len(TxtM620(Index))
    TxtM620(Index).BackColor = &H80000016
End Sub
Private Sub TxtM620_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM620(2) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM620(2)
            FrmGridLivSpedPisCofinsAjusTPisCof.Show
        End If
    End If
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtM620(6) = ""
            FocoPoint = True
            FGrid = True
            Set Foco = Me.TxtM620(6)
            FrmGridContSpedEcfPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtM620_KeyPress(Index As Integer, KeyAscii As Integer)
    If TxtM620(Index).Enabled = False Then Exit Sub
    If ListaM610.ListIndex < 0 Then
        KeyAscii = 0
        MsgBox "Selecione uma Natureza", vbExclamation, "Atenção !!!"
        ListaM610.SetFocus
        Exit Sub
    End If
    If ListaM600.ListCount = 0 Then
        KeyAscii = 0
        MsgBox "Faça a Apuração", vbExclamation, "Atenção !!!"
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
End Sub
Private Sub TxtM620_LostFocus(Index As Integer)
    MensStatusBar ""
    TxtM620(Index).BackColor = &H80000005
    If TxtM620(Index) = "" Then Exit Sub
    If Index = 0 Then
        TxtM620(Index) = PFormat(TxtM620(Index), "#")
        If Not (TxtM620(Index) = "0" Or TxtM620(Index) = "1") Then
            TxtM620(Index).SetFocus
            Exit Sub
        End If
    End If
    If Index = 1 Then TxtM620(Index) = PFormat(TxtM620(Index), "99999999#,##")
    If Index = 2 Then
        If TxtM620(Index) = "" Then Exit Sub
        TxtM620(Index) = Trim(TxtM620(Index))
        SQL = " SELECT * FROM   LivSpedPisCofinsAjusTPisCof WHERE  Codigo=" + MSqlStr(TxtM620(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM620(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "AJUSTE"
            TxtM620(Index + 1).SelStart = 0
            TxtM620(Index + 1).SelLength = Len(TxtM620(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 3 Then
        If TxtM620(Index) = "" Then Exit Sub
        If TxtM620(Index) >= "50" Then
            MsgBox "Cst Invalido", vbExclamation, "Atenção !!!"
            TxtM620(Index).SetFocus
            Exit Sub
        End If
        SQL = " SELECT * FROM   LivSTributariaPisCofins WHERE  Codigo=" + MSqlStr(TxtM620(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM620(Index).SetFocus
        Else
            MsgBox TblCons("Descricao"), , "CST"
            TxtM620(Index + 1).SelStart = 0
            TxtM620(Index + 1).SelLength = Len(TxtM620(Index + 1))
        End If
        Set TblCons = Nothing
    End If
    If Index = 4 Then TxtM620(Index) = PFormat(TxtM620(Index), "######")
    If Index = 6 Then
        If TxtM620(Index) = "" Then Exit Sub
        TxtM620(Index) = Trim(TxtM620(Index))
        SQL = " SELECT Classificacao,Descricao FROM   ContSpedEcfPlano" + Chr(13)
        SQL = SQL + " WHERE  Classificacao=" + MSqlStr(TxtM620(Index)) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtM620(Index).SetFocus
        Else
            Lbl620Des(Index) = TblCons("Descricao")
        End If
        Set TblCons = Nothing
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdOkM620_Click()
    '****************************************************************************************************************************
    If TxtM620(0) = "" Then TxtM620(0).SetFocus: Exit Sub
    If TxtM620(1) = "" Then TxtM620(1).SetFocus: Exit Sub
    If TxtM620(2) = "" Then TxtM620(2).SetFocus: Exit Sub
    If TxtM620(3) = "" Then TxtM620(3).SetFocus: Exit Sub
    If TxtM620(4) = "" Then TxtM620(4).SetFocus: Exit Sub
    If TxtM620(5) = "" Then TxtM620(5).SetFocus: Exit Sub
    If TxtM620(6) = "" Then TxtM620(6).SetFocus: Exit Sub
    If TxtM620(8) = "" Then TxtM620(8).SetFocus: Exit Sub
    If TxtM620(9) = "" Then TxtM620(9).SetFocus: Exit Sub
    If TxtM620(7) = "" Then TxtM620(7).SetFocus: Exit Sub
    '****************************************************************************************************************************
    Ms = "  " + TxtM620(0) + "   "
    Ms = Ms + PFormat(TxtM620(1), "9999999#,##") + "  "
    Ms = Ms + MLeftSt(TxtM620(2), 2) + "   "
    Ms = Ms + MLeftSt(TxtM620(3), 2) + " "
    Ms = Ms + MLeftSt(TxtM620(4), 6) + " "
    Ms = Ms + MLeftSt(TxtM620(5), 60) + " "
    Ms = Ms + MLeftSt(TxtM620(6), 19) + " "
    Ms = Ms + MLeftSt(TxtM620(7), 100) + " "
    Ms = Ms + MLeftSt(TxtM620(8), 20) + " "
    Ms = Ms + MLeftSt(TxtM620(9), 50) + " "
    '****************************************************************************************************************************
    For A = 0 To ListaM620.ListCount - 1
        If Trim(ListaM620.List(A)) = Trim(Ms) Then
            ListaM620.ListIndex = A
            CmdOkM620.Enabled = False
            If DigitouM620 = True Then GoTo 1000
            For ALoop = 0 To 9
                TxtM620(ALoop) = ""
            Next ALoop
            Lbl620Des(6) = ""
            '********************************************************************************************************************
            ListaM620.ListIndex = -1
            '********************************************************************************************************************
            ListaM610.SetFocus
            '********************************************************************************************************************
            GoTo 1000
        End If
    Next A
    '****************************************************************************************************************************
    DigitouM620 = True
    GravouM620 = False
    '****************************************************************************************************************************
    ListaM620.AddItem (Ms)
    '****************************************************************************************************************************
    ListaM620.ListIndex = ListaM620.ListCount - 1
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    CmdOkM620.Enabled = False
    For ALoop = 0 To 9
        TxtM620(0).Enabled = False
    Next ALoop
    CmdGravarM620.Enabled = True
    '****************************************************************************************************************************
    CmdGravarM620.SetFocus
End Sub
Private Sub CmdGravarM620_Click()
    '****************************************************************************************************************************
    GravouM620 = True
    DigitouM620 = False
    '****************************************************************************************************************************
    Gravar620
    '****************************************************************************************************************************
    CmdGravarM620.Enabled = False
    '****************************************************************************************************************************
    For ALoop = 0 To 9
        TxtM620(ALoop) = ""
    Next ALoop
    '****************************************************************************************************************************
End Sub
Private Sub CmdGravarM620_LostFocus()
    If GravouM620 = False Then
        '************************************************************************************************************************
        TxtM620(0) = ""
        TxtM620(1) = ""
        TxtM620(2) = ""
        TxtM620(3) = ""
        TxtM620(4) = ""
        TxtM620(5) = ""
        TxtM620(6) = ""
        TxtM620(7) = ""
        TxtM620(8) = ""
        TxtM620(9) = ""
        Lbl620Des(6) = ""
        '************************************************************************************************************************
        ListaM620.RemoveItem (ListaM620.ListCount - 1)
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub CmdSair_Click()
    Unload Me
End Sub
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    FrmLivSpedPisCofins.Show
End Sub


