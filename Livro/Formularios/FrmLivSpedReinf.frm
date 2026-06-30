VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmLivSpedReinf 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "EFD-REINF-Escrituração Fiscal Digital das Retenções e Informações da Contribuição Previdenciária Substituída"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13470
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivSpedReinf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   13470
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FramePrincipal 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13445
      Begin Threed.SSCheck Chk4020Agregado 
         Height          =   165
         Left            =   9100
         TabIndex        =   85
         Top             =   1350
         Width           =   1450
         _Version        =   65536
         _ExtentX        =   2558
         _ExtentY        =   291
         _StockProps     =   78
         Caption         =   ": 4020-Agregado"
         ForeColor       =   12583104
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   1
      End
      Begin VB.Frame Fra_Url 
         Height          =   6345
         Left            =   13160
         TabIndex        =   12
         Top             =   1350
         Visible         =   0   'False
         Width           =   11445
         Begin VB.TextBox TxtUrl_R4099 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   32
            Top             =   2850
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R4098 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   30
            Top             =   2550
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2099_ConsProd_Ass 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   40
            Top             =   4050
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_Lote_Ass 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   44
            Top             =   4650
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R4020 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   28
            Top             =   2250
            Width           =   8000
         End
         Begin VB.CommandButton CmdUrlSair 
            Caption         =   "&Sair"
            Height          =   1000
            Left            =   210
            Picture         =   "FrmLivSpedReinf.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   45
            ToolTipText     =   "Sair"
            Top             =   5070
            Width           =   11000
         End
         Begin VB.TextBox TxtUrl_Comunica_Ass 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   38
            Top             =   3750
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2099_Cons_Ass 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   26
            Top             =   1950
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_Comunica 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   36
            Top             =   3450
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_Lote 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   42
            Top             =   4350
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2099_Cons 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   24
            Top             =   1650
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R9000 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   34
            Top             =   3150
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R1000 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   14
            Top             =   150
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2010 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   16
            Top             =   450
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2055 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   18
            Top             =   750
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2098 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   20
            Top             =   1050
            Width           =   8000
         End
         Begin VB.TextBox TxtUrl_R2099 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2500
            TabIndex        =   22
            Top             =   1350
            Width           =   8000
         End
         Begin VB.Label LblUrl_R4099 
            AutoSize        =   -1  'True
            Caption         =   "&URL R4099-Fechamento"
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   195
            TabIndex        =   31
            Top             =   2850
            Width           =   1755
         End
         Begin VB.Label LblUrl_R4098 
            AutoSize        =   -1  'True
            Caption         =   "&URL R4099-Reabertrura: "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   195
            TabIndex        =   29
            Top             =   2550
            Width           =   1830
         End
         Begin VB.Label LblUrl_R2099_ConsProd_Ass 
            AutoSize        =   -1  'True
            Caption         =   "&Url R2099-ConsProd_Assicrono "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   39
            Top             =   4050
            Width           =   2355
         End
         Begin VB.Label LblUrl_Lote_Ass 
            AutoSize        =   -1  'True
            Caption         =   "&URL Lote  Assíncrono:  "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   43
            Top             =   4650
            Width           =   1725
         End
         Begin VB.Label LblUrl_R4020 
            AutoSize        =   -1  'True
            Caption         =   "&URL R4020: "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   27
            Top             =   2250
            Width           =   900
         End
         Begin VB.Label LblUrl_Comunica_Ass 
            AutoSize        =   -1  'True
            Caption         =   "&URL Comunicação Assíncrono: "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   37
            Top             =   3750
            Width           =   2295
         End
         Begin VB.Label LblUrl_R2099_Cons_Ass 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2099-Cons. Assíncrono:"
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   25
            Top             =   1950
            Width           =   2220
         End
         Begin VB.Label LblUrl_Lote 
            AutoSize        =   -1  'True
            Caption         =   "&URL Lote : "
            Height          =   210
            Left            =   200
            TabIndex        =   41
            Top             =   4350
            Width           =   795
         End
         Begin VB.Label LblUrl_Comunica 
            AutoSize        =   -1  'True
            Caption         =   "&URL Comunicação : "
            Height          =   210
            Left            =   200
            TabIndex        =   35
            Top             =   3450
            Width           =   1455
         End
         Begin VB.Label LblUrl_R2099_Cons 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2099-Consulta: "
            ForeColor       =   &H00C000C0&
            Height          =   210
            Left            =   195
            TabIndex        =   23
            Top             =   1650
            Width           =   1590
         End
         Begin VB.Label LblUrl_R9000 
            AutoSize        =   -1  'True
            Caption         =   "&URL R9000: "
            ForeColor       =   &H000040C0&
            Height          =   210
            Left            =   200
            TabIndex        =   33
            Top             =   3150
            Width           =   900
         End
         Begin VB.Label LblUrl_R1000 
            AutoSize        =   -1  'True
            Caption         =   "&URL R1000 : "
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   200
            TabIndex        =   13
            Top             =   150
            Width           =   945
         End
         Begin VB.Label LblUrl_R2010 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2010 : "
            Height          =   210
            Left            =   200
            TabIndex        =   15
            Top             =   450
            Width           =   945
         End
         Begin VB.Label LblUrl_R2055 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2055 : "
            ForeColor       =   &H00008000&
            Height          =   210
            Left            =   200
            TabIndex        =   17
            Top             =   750
            Width           =   945
         End
         Begin VB.Label LblUrl_R2098 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2098 : "
            ForeColor       =   &H00C00000&
            Height          =   210
            Left            =   200
            TabIndex        =   19
            Top             =   1050
            Width           =   945
         End
         Begin VB.Label LblUrl_R2099 
            AutoSize        =   -1  'True
            Caption         =   "&URL R2099: "
            ForeColor       =   &H00C000C0&
            Height          =   210
            Left            =   200
            TabIndex        =   21
            Top             =   1350
            Width           =   900
         End
      End
      Begin Threed.SSCommand CmdUrl 
         Height          =   225
         Left            =   180
         TabIndex        =   9
         Top             =   510
         Width           =   3375
         _Version        =   65536
         _ExtentX        =   5953
         _ExtentY        =   397
         _StockProps     =   78
         Caption         =   "&URL"
         ForeColor       =   12583104
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame FraLista 
         Height          =   3450
         Left            =   10000
         TabIndex        =   72
         Top             =   3080
         Visible         =   0   'False
         Width           =   13355
         Begin VB.ListBox ListaLista 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2370
            Left            =   100
            TabIndex        =   73
            Top             =   450
            Width           =   13085
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
            Height          =   210
            Left            =   4750
            TabIndex        =   84
            Top             =   2850
            Width           =   3825
         End
         Begin VB.Label LblTitLista 
            BackColor       =   &H80000002&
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
            Height          =   210
            Left            =   130
            TabIndex        =   74
            Top             =   230
            Width           =   13000
         End
      End
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8880
         MaxLength       =   3
         TabIndex        =   82
         Top             =   2730
         Visible         =   0   'False
         Width           =   500
      End
      Begin VB.Frame FraRecibo 
         Height          =   3450
         Left            =   12740
         TabIndex        =   69
         Top             =   5200
         Visible         =   0   'False
         Width           =   13355
         Begin VB.ListBox ListaRecibo 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2370
            Left            =   100
            TabIndex        =   71
            ToolTipText     =   "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
            Top             =   450
            Width           =   13085
         End
         Begin VB.Label LblTitRecibo 
            BackColor       =   &H80000002&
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
            Height          =   210
            Left            =   130
            TabIndex        =   70
            Top             =   230
            Width           =   13000
         End
      End
      Begin VB.TextBox TxtSenar 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5950
         TabIndex        =   80
         Top             =   2700
         Visible         =   0   'False
         Width           =   570
      End
      Begin VB.TextBox TxtRat 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4450
         TabIndex        =   78
         Top             =   2700
         Visible         =   0   'False
         Width           =   570
      End
      Begin VB.CheckBox ChkR2055 
         Caption         =   "R2055 - Aquisição de Produção Rural "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   51
         Top             =   710
         Width           =   7500
      End
      Begin VB.CheckBox ChkR9000 
         Caption         =   "R9000 - Exclusão de eventos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   59
         Top             =   2310
         Width           =   4065
      End
      Begin VB.CheckBox ChkR5011 
         Caption         =   "R5011 - Bases e tributos consolidados por período"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   4900
         TabIndex        =   58
         Top             =   2110
         Visible         =   0   'False
         Width           =   7500
      End
      Begin VB.CheckBox ChkR5001 
         Caption         =   "R5001 - Bases e tributos por evento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0FF&
         Height          =   240
         Left            =   4900
         TabIndex        =   57
         Top             =   1910
         Visible         =   0   'False
         Width           =   7500
      End
      Begin VB.CheckBox ChkR4099 
         Caption         =   "R4099 - Fechamento dos eventos periódicos série R-4000"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   56
         Top             =   1710
         Width           =   7500
      End
      Begin VB.CheckBox ChkR4098 
         Caption         =   "R4099 - Reabertura dos eventos periódicos série R-4000 "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   55
         Top             =   1510
         Width           =   7500
      End
      Begin VB.CheckBox ChkR4020 
         Caption         =   "R4020 - Retenção na fonte - Pessoa Jurídica"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   54
         Top             =   1310
         Width           =   7500
      End
      Begin VB.CheckBox ChkR2099 
         Caption         =   "R2099 - Fechamento dos eventos periódicos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   53
         Top             =   1110
         Width           =   7500
      End
      Begin VB.CheckBox ChkR2098 
         Caption         =   "R2098 - Reabertura dos eventos periódicos  "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   52
         Top             =   910
         Width           =   7500
      End
      Begin VB.CheckBox ChkR2010 
         Caption         =   "R2010 - Retenção Contr. Previdênciária - Serv. tomados"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   50
         Top             =   510
         Width           =   7500
      End
      Begin VB.Timer Timer1 
         Enabled         =   0   'False
         Interval        =   5000
         Left            =   810
         Top             =   5880
      End
      Begin VB.Frame FraR1000 
         BorderStyle     =   0  'None
         Height          =   250
         Left            =   7100
         TabIndex        =   60
         Top             =   200
         Visible         =   0   'False
         Width           =   5300
         Begin VB.OptionButton OptR1000 
            Caption         =   "Exclusão"
            Height          =   210
            Index           =   2
            Left            =   3200
            TabIndex        =   63
            Top             =   0
            Width           =   1000
         End
         Begin VB.OptionButton OptR1000 
            Caption         =   "Alteração"
            Height          =   210
            Index           =   1
            Left            =   1700
            TabIndex        =   62
            Top             =   0
            Width           =   1000
         End
         Begin VB.OptionButton OptR1000 
            Caption         =   "Inclusão"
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
            Index           =   0
            Left            =   0
            TabIndex        =   61
            Top             =   0
            Value           =   -1  'True
            Width           =   1000
         End
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   10450
         TabIndex        =   67
         ToolTipText     =   "Click para Selecionar"
         Top             =   2350
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.TextBox TxtRecibo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   850
         TabIndex        =   65
         Top             =   1800
         Visible         =   0   'False
         Width           =   2760
      End
      Begin VB.Frame FraRetificado 
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   120
         TabIndex        =   5
         Top             =   180
         Width           =   3600
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Retorno"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   225
            Index           =   2
            Left            =   2600
            TabIndex        =   8
            Top             =   0
            Width           =   1100
         End
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Retificado"
            ForeColor       =   &H000000FF&
            Height          =   225
            Index           =   1
            Left            =   1200
            TabIndex        =   7
            Top             =   0
            Width           =   1100
         End
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Normal"
            Height          =   225
            Index           =   0
            Left            =   0
            TabIndex        =   6
            Top             =   0
            Width           =   945
         End
      End
      Begin VB.Frame FraPeriodo 
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   90
         TabIndex        =   1
         Top             =   2100
         Width           =   3495
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   750
            MaxLength       =   10
            TabIndex        =   2
            Top             =   50
            Width           =   1200
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2300
            MaxLength       =   10
            TabIndex        =   4
            Top             =   50
            Width           =   1200
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo :"
            Height          =   210
            Left            =   0
            TabIndex        =   64
            Top             =   45
            Width           =   630
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2050
            TabIndex        =   3
            Top             =   50
            Width           =   120
         End
      End
      Begin VB.CheckBox ChkR1000 
         Caption         =   "R1000 - Contribuinte"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4900
         TabIndex        =   49
         Top             =   310
         UseMaskColor    =   -1  'True
         Width           =   3000
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   3210
         TabIndex        =   11
         Top             =   3400
         Visible         =   0   'False
         Width           =   6840
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   10000
         Picture         =   "FrmLivSpedReinf.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Sair"
         Top             =   4700
         Width           =   3333
      End
      Begin VB.CommandButton CmdListar 
         Caption         =   "&Listar"
         Height          =   1000
         Left            =   5250
         Picture         =   "FrmLivSpedReinf.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Bloco de Notas"
         Top             =   4700
         Width           =   3333
      End
      Begin VB.CommandButton CmdGerarValidar 
         Caption         =   "&Gerar XML/Validar XSD"
         Height          =   1000
         Left            =   670
         Picture         =   "FrmLivSpedReinf.frx":156C
         Style           =   1  'Graphical
         TabIndex        =   46
         ToolTipText     =   "Gerar arquivo XML"
         Top             =   4700
         Width           =   3333
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   30
         Top             =   5850
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
      End
      Begin Threed.SSFrame FraAmbiente 
         Height          =   645
         Left            =   100
         TabIndex        =   75
         Top             =   2700
         Visible         =   0   'False
         Width           =   3675
         _Version        =   65536
         _ExtentX        =   6482
         _ExtentY        =   1138
         _StockProps     =   14
         Caption         =   "A M B I E N T E"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.OptionButton OptAmbiente 
            Caption         =   "Produção"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   285
            Index           =   1
            Left            =   2280
            TabIndex        =   77
            Top             =   300
            Value           =   -1  'True
            Width           =   1365
         End
         Begin VB.OptionButton OptAmbiente 
            Caption         =   "Homologação/Teste"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   285
            Index           =   0
            Left            =   60
            TabIndex        =   76
            Top             =   300
            Width           =   2145
         End
      End
      Begin VB.Label LblTipoMovimento 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento do Funrural :"
         Height          =   210
         Left            =   6660
         TabIndex        =   83
         Top             =   2730
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Label LblSenar 
         AutoSize        =   -1  'True
         Caption         =   "&%Senar :"
         Height          =   210
         Left            =   5200
         TabIndex        =   81
         Top             =   2700
         Visible         =   0   'False
         Width           =   675
      End
      Begin VB.Label LblRat 
         AutoSize        =   -1  'True
         Caption         =   "&%Rat :"
         Height          =   210
         Left            =   3900
         TabIndex        =   79
         Top             =   2700
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label LblLista 
         AutoSize        =   -1  'True
         Caption         =   "&Registro a Excluir: "
         Height          =   210
         Left            =   9040
         TabIndex        =   68
         Top             =   2350
         Visible         =   0   'False
         Width           =   1350
      End
      Begin VB.Label LblRecibo 
         AutoSize        =   -1  'True
         Caption         =   "&Recibo :"
         Height          =   210
         Left            =   105
         TabIndex        =   66
         Top             =   1800
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Image Image2 
         Height          =   435
         Left            =   5360
         Picture         =   "FrmLivSpedReinf.frx":1876
         Top             =   5820
         Width           =   4320
      End
      Begin VB.Image CmdLocalizar 
         Height          =   435
         Left            =   10140
         Picture         =   "FrmLivSpedReinf.frx":7A98
         Stretch         =   -1  'True
         ToolTipText     =   "Localizar Arquivos"
         Top             =   3330
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label LblArquivo 
         AutoSize        =   -1  'True
         Caption         =   "&Arquivo  (Caminho e Nome) :"
         Height          =   210
         Left            =   650
         TabIndex        =   10
         Top             =   3400
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   990
         Left            =   120
         Picture         =   "FrmLivSpedReinf.frx":8362
         Stretch         =   -1  'True
         Top             =   780
         Width           =   3500
      End
   End
End
Attribute VB_Name = "FrmLivSpedReinf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Ambiente  As String
Dim CertificadoVx509  As String
Dim MovimentoOk As Boolean
Dim PrivateKey As String
Dim Sequencial As String
Dim UrlComunicacaoRetorno As String
Dim Url_R2099_Cons_Ass As String
Dim Url_R2099_ConsProd_ASS As String
Dim Url_Comunica As String
Dim Url_ComunicaProd As String
Dim Url_Comunica_Ass As String
Dim Url_R2099_Cons As String
Dim Url_R2099_ConsProd As String
Dim XmlBuffer As Integer
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 13595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    FraRetificado.BorderStyle = 0
    OptRetificado(0).Value = True
    '****************************************************************************************************************************
    On Error Resume Next
    MkDir "F:\Integrado"
    MkDir "F:\Integrado\" + CaminhoOracle
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\Reinf"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM")
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    SQL = " SELECT * FROM Reinf_Url"
    Set TblConsUrl = AbreTabela.SqlSELECT(SQL)
    If TblConsUrl.EOF Then
        SQL = " INSERT INTO Reinf_Url (Url_Lote) " + Chr(13)
        SQL = SQL + " SELECT NULL FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsUrl = Nothing
    '****************************************************************************************************************************
    Fra_Url.Top = 0
    Fra_Url.Left = 0
    '****************************************************************************************************************************
    SQL = " SELECT * FROM Reinf_Url"
    Set TblConsUrl = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtUrl_Lote = TblConsUrl("Url_Lote")
    TxtUrl_Lote_Ass = TblConsUrl("Url_Lote_Ass")
    TxtUrl_Comunica = TblConsUrl("Url_Comunica")
    TxtUrl_Comunica_Ass = TblConsUrl("Url_Comunica_Ass")
    TxtUrl_R1000 = MNull(TblConsUrl("Url_R1000"))
    TxtUrl_R2010 = MNull(TblConsUrl("Url_R2010"))
    TxtUrl_R2055 = MNull(TblConsUrl("Url_R2055"))
    TxtUrl_R2098 = MNull(TblConsUrl("Url_R2098"))
    TxtUrl_R2099 = MNull(TblConsUrl("Url_R2099"))
    TxtUrl_R2099_Cons_Ass = MNull(TblConsUrl("Url_R2099_Cons_Ass"))
    TxtUrl_R2099_ConsProd_Ass = MNull(TblConsUrl("Url_R2099_ConsProd_Ass"))
    TxtUrl_R4020 = MNull(TblConsUrl("Url_R4020"))
    TxtUrl_R4098 = MNull(TblConsUrl("Url_R4098"))
    TxtUrl_R4099 = MNull(TblConsUrl("Url_R4099"))
    TxtUrl_R9000 = MNull(TblConsUrl("Url_R9000"))
    TxtUrl_R2099_Cons = MNull(TblConsUrl("Url_R2099_Cons"))
    TxtRat = PFormat(TblConsUrl("URL_R2055Rat"), "9#,##")
    TxtSenar = PFormat(TblConsUrl("URL_R2055Senar"), "9#,##")
    TxtTipoMovimento = MNull(TblConsUrl("Url_R2055TpMov"))
    '****************************************************************************************************************************
    Url_R2099 = MNull(TblConsUrl("Url_R2099"))
    Url_ComunicaProd = MNull(TblConsUrl("Url_ComunicaProd"))
    Url_Comunica = TblConsUrl("Url_Comunica")
    Url_Comunica_Ass = TblConsUrl("Url_Comunica_Ass")
    Url_R2099_ConsProd = TblConsUrl("Url_R2099_ConsProd")
    '****************************************************************************************************************************
    UrlComunicacaoRetorno = MNull(TblConsUrl("URL_R2099_CONSPROD"))
    '****************************************************************************************************************************
    Set TblConsUrl = Nothing
    '****************************************************************************************************************************
    TxtUrl_Lote.Enabled = True
    TxtUrl_Lote_Ass.Enabled = True
    TxtUrl_Comunica.Enabled = True
    TxtUrl_Comunica_Ass.Enabled = True
    TxtUrl_R1000.Enabled = True
    TxtUrl_R2010.Enabled = True
    TxtUrl_R2055.Enabled = True
    TxtUrl_R2098.Enabled = True
    TxtUrl_R2099.Enabled = True
    TxtUrl_R2099_Cons.Enabled = True
    TxtUrl_R4020.Enabled = True
    TxtUrl_R4098.Enabled = True
    TxtUrl_R4099.Enabled = True
    TxtUrl_R9000.Enabled = True
    '****************************************************************************************************************************
    FraRecibo.Top = 3200
    FraRecibo.Left = 60
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    FraLista.Top = 3200
    FraLista.Left = 60
    FraLista.Visible = False
    '****************************************************************************************************************************
    OptAmbiente(1).Value = True
    Ambiente = "1"
    TxtUrl_Comunica = Url_ComunicaProd
    TxtUrl_R2099_Cons = Url_R2099_ConsProd
    '****************************************************************************************************************************
    SQL = "DELETE ReInfGems WHERE ID IN (SELECT ID FROM Reinf WHERE ProtocoloEnvio IS NULL)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE Reinf WHERE  Registro = 'R9000' AND  ProtocoloEnvioOrigem IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE ReInfGems WHERE ID IN (SELECT ID FROM  Reinf" + Chr(13)
    SQL = SQL + "                        WHERE  ProtocoloEnvio IN (SELECT ProtocoloEnvioOrigem FROM Reinf WHERE  Registro = 'R9000' AND ProtocoloEnvio IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND                    ID IN (SELECT ID FROM ReInfGems)" + Chr(13)
    SQL = SQL + "                        )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    OptRetificado_Click (0)
End Sub
'*******************************************************************************************************************************
Private Sub CmdUrl_Click()
    Fra_Url.Visible = True
    TxtUrl_R1000.SetFocus
End Sub
'*******************************************************************************************************************************
Private Sub CmdUrlSair_Click()
    Fra_Url.Visible = False
End Sub
'*******************************************************************************************************************************
Private Sub OptAmbiente_Click(Index As Integer)
    If Index = 0 Then
       Ambiente = "2"
       TxtUrl_Comunica = Url_Comunica
       TxtUrl_R2099_Cons = Url_R2099_Cons
       Url_Comunica = Url_Comunica
       Url_R2099_Cons = Url_R2099_Cons
    End If
    If Index = 1 Then
        Ambiente = "1"
        TxtUrl_Comunica = Url_ComunicaProd
        TxtUrl_R2099_Cons = Url_R2099_ConsProd
        Url_Comunica = Url_ComunicaProd
        Url_R2099_Cons = Url_R2099_ConsProd
    End If
End Sub
'*******************************************************************************************************************************
Private Sub TxtUrl_Lote_GotFocus()
    TxtUrl_Lote.SelStart = 0
    TxtUrl_Lote.SelLength = Len(TxtUrl_Lote)
    TxtUrl_Lote.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Lote_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Lote_LostFocus()
    TxtUrl_Lote.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_Lote = " + MSqlStr(TxtUrl_Lote)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_Lote_Ass_GotFocus()
    TxtUrl_Lote_Ass.SelStart = 0
    TxtUrl_Lote_Ass.SelLength = Len(TxtUrl_Lote_Ass)
    TxtUrl_Lote_Ass.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Lote_Ass_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Lote_Ass_LostFocus()
    TxtUrl_Lote_Ass.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_Lote_Ass = " + MSqlStr(TxtUrl_Lote_Ass)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_Comunica_GotFocus()
    TxtUrl_Comunica.SelStart = 0
    TxtUrl_Comunica.SelLength = Len(TxtUrl_Comunica)
    TxtUrl_Comunica.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Comunica_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Comunica_LostFocus()
    TxtUrl_Comunica.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_Comunica = " + MSqlStr(TxtUrl_Comunica)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_Comunica_Ass_GotFocus()
    TxtUrl_Comunica_Ass.SelStart = 0
    TxtUrl_Comunica_Ass.SelLength = Len(TxtUrl_Comunica_Ass)
    TxtUrl_Comunica_Ass.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Comunica_Ass_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Comunica_Ass_LostFocus()
    TxtUrl_Comunica_Ass.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_Comunica_Ass = " + MSqlStr(TxtUrl_Comunica_Ass)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R1000_GotFocus()
    TxtUrl_R1000.SelStart = 0
    TxtUrl_R1000.SelLength = Len(TxtUrl_R1000)
    TxtUrl_R1000.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R1000_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R1000_LostFocus()
    TxtUrl_R1000.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R1000 = " + MSqlStr(TxtUrl_R1000)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2010_GotFocus()
    TxtUrl_R2010.SelStart = 0
    TxtUrl_R2010.SelLength = Len(TxtUrl_R2010)
    TxtUrl_R2010.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2010_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2010_LostFocus()
    TxtUrl_R2010.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2010 = " + MSqlStr(TxtUrl_R2010)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2055_GotFocus()
    TxtUrl_R2055.SelStart = 0
    TxtUrl_R2055.SelLength = Len(TxtUrl_R2055)
    TxtUrl_R2055.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2055_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2055_LostFocus()
    TxtUrl_R2055.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2055 = " + MSqlStr(TxtUrl_R2055)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2098_GotFocus()
    TxtUrl_R2098.SelStart = 0
    TxtUrl_R2098.SelLength = Len(TxtUrl_R2098)
    TxtUrl_R2098.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2098_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2098_LostFocus()
    TxtUrl_R2098.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2098 = " + MSqlStr(TxtUrl_R2098)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2099_GotFocus()
    TxtUrl_R2099.SelStart = 0
    TxtUrl_R2099.SelLength = Len(TxtUrl_R2099)
    TxtUrl_R2099.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2099_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2099_LostFocus()
    TxtUrl_R2099.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2099 = " + MSqlStr(TxtUrl_R2099)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2099_Cons_GotFocus()
    TxtUrl_R2099_Cons.SelStart = 0
    TxtUrl_R2099_Cons.SelLength = Len(TxtUrl_R2099_Cons)
    TxtUrl_R2099_Cons.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2099_Cons_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2099_Cons_LostFocus()
    TxtUrl_R2099_Cons.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2099_Cons = " + MSqlStr(TxtUrl_R2099_Cons)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2099_Cons_Ass_GotFocus()
    TxtUrl_R2099_Cons_Ass.SelStart = 0
    TxtUrl_R2099_Cons_Ass.SelLength = Len(TxtUrl_R2099_Cons_Ass)
    TxtUrl_R2099_Cons_Ass.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2099_Cons_Ass_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2099_Cons_Ass_LostFocus()
    TxtUrl_R2099_Cons_Ass.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2099_Cons_Ass = " + MSqlStr(TxtUrl_R2099_Cons_Ass)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R2099_ConsProd_Ass_GotFocus()
    TxtUrl_R2099_ConsProd_Ass.SelStart = 0
    TxtUrl_R2099_ConsProd_Ass.SelLength = Len(TxtUrl_R2099_ConsProd_Ass)
    TxtUrl_R2099_ConsProd_Ass.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R2099_ConsProd_Ass_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R2099_ConsProd_Ass_LostFocus()
    TxtUrl_R2099_ConsProd_Ass.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R2099_ConsProd_Ass = " + MSqlStr(TxtUrl_R2099_ConsProd_Ass)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R4020_GotFocus()
    TxtUrl_R4020.SelStart = 0
    TxtUrl_R4020.SelLength = Len(TxtUrl_R4020)
    TxtUrl_R4020.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R4020_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R4020_LostFocus()
    TxtUrl_R4020.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R4020 = " + MSqlStr(TxtUrl_R4020)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R4098_GotFocus()
    TxtUrl_R4098.SelStart = 0
    TxtUrl_R4098.SelLength = Len(TxtUrl_R4098)
    TxtUrl_R4098.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R4098_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R4098_LostFocus()
    TxtUrl_R4098.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R4098 = " + MSqlStr(TxtUrl_R4098)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R4099_GotFocus()
    TxtUrl_R4099.SelStart = 0
    TxtUrl_R4099.SelLength = Len(TxtUrl_R4099)
    TxtUrl_R4099.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R4099_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R4099_LostFocus()
    TxtUrl_R4099.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R4099 = " + MSqlStr(TxtUrl_R4099)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtUrl_R9000_GotFocus()
    TxtUrl_R9000.SelStart = 0
    TxtUrl_R9000.SelLength = Len(TxtUrl_R9000)
    TxtUrl_R9000.BackColor = &H80000016
End Sub
Private Sub TxtUrl_R9000_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtUrl_R9000_LostFocus()
    TxtUrl_R9000.BackColor = &H80000005
    SQL = " UPDATE Reinf_Url SET" + Chr(13)
    SQL = SQL + " Url_R9000 = " + MSqlStr(TxtUrl_R9000)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdImportar.SetFocus: Exit Sub
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub TxtDataInicio_GotFocus()
    If TxtEmpresa <> "" And (TxtDataInicio = "" Or Val(TxtDataInicio) = 0) Then
        TxtDataInicio = CStr(TblWorkEmp("Data"))
    End If
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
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
Private Sub TxtDataInicio_LostFocus()
    TxtDataInicio.BackColor = &H80000005
    If Len(TxtDataInicio) <> 0 Then
        Set Foco = Me.TxtDataInicio
        TxtDataInicio = MFormat(TxtDataInicio, "##/##/####")
    End If
    ChkR1000.Value = Unchecked
    ChkR2010.Value = Unchecked
    ChkR2055.Value = Unchecked
    ChkR2098.Value = Unchecked
    ChkR2099.Value = Unchecked
    ChkR4020.Value = Unchecked
    ChkR4098.Value = Unchecked
    ChkR4099.Value = Unchecked
    ChkR5001.Value = Unchecked
    ChkR5011.Value = Unchecked
    ChkR9000.Value = Unchecked
    ListaLista.Clear
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = CStr(TblWorkEmp("Data"))
    End If
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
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
Private Sub TxtDataTermino_LostFocus()
    TxtDataTermino.BackColor = &H80000005
    If Len(TxtDataTermino) <> 0 Then
        Set Foco = Me.TxtDataTermino
        TxtDataTermino = MFormat(TxtDataTermino, "##/##/####")
    End If
    ChkR1000.Value = Unchecked
    ChkR2010.Value = Unchecked
    ChkR2055.Value = Unchecked
    ChkR2098.Value = Unchecked
    ChkR2099.Value = Unchecked
    ChkR4020.Value = Unchecked
    ChkR4098.Value = Unchecked
    ChkR4099.Value = Unchecked
    ChkR5001.Value = Unchecked
    ChkR5011.Value = Unchecked
    ChkR9000.Value = Unchecked
    ListaLista.Clear
End Sub
Private Sub TxtRecibo_GotFocus()
    TxtRecibo.SelStart = 0
    TxtRecibo.SelLength = Len(TxtRecibo)
    TxtRecibo.BackColor = &H80000016
End Sub
Private Sub TxtRecibo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecibo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Or KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecibo_LostFocus()
    TxtRecibo.BackColor = &H80000005
    'TxtRecibo = Trim(Replace(TxtRecibo, "-", ""))
End Sub
'********************************************************************************************************************************
Private Sub TxtRat_GotFocus()
    TxtRat.SelStart = 0
    TxtRat.SelLength = Len(TxtRat)
    TxtRat.BackColor = &H80000016
End Sub
Private Sub TxtRat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRat_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRat_LostFocus()
    TxtRat.BackColor = &H80000005
    TxtRat = Trim(PFormat(TxtRat, "9#,##"))
    '****************************************************************************************************************************
    SQL = " UPDATE Reinf_Url SET URL_R2055Rat = " + MSqlNum(TxtRat)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub TxtSenar_GotFocus()
    TxtSenar.SelStart = 0
    TxtSenar.SelLength = Len(TxtSenar)
    TxtSenar.BackColor = &H80000016
End Sub
Private Sub TxtSenar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSenar_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSenar_LostFocus()
    TxtSenar.BackColor = &H80000005
    TxtSenar = Trim(PFormat(TxtSenar, "9#,##"))
    '****************************************************************************************************************************
    SQL = " UPDATE Reinf_Url SET URL_R2055Senar = " + MSqlNum(TxtSenar)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub TxtTipoMovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
    DescricaoTipoMovimento
    '****************************************************************************************************************************
    SQL = " UPDATE Reinf_Url SET Url_R2055TpMov = " + MSqlStr(TxtTipoMovimento)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub DescricaoTipoMovimento()
    If TxtTipoMovimento = "" Then Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Nome")
    Else
        If TxtTipoMovimento <> "" Then
            MsgBox "Não Cadastrado Tipo de TipoMovimento", vbExclamation, "Atenção !!!"
            TxtTipoMovimento = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
'********************************************************************************************************************************
Private Sub Lista_Click()
    '****************************************************************************************************************************
    LblTitRecibo = ""
    LblTitRecibo = LblTitRecibo + MCenterSt("PROTOCOLO ENVIO", 26) + " "
    LblTitRecibo = LblTitRecibo + "EE" + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("CHAVE ACESSO", 36) + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("PERÍODO", 17) + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("TRANSMISSÃO", 14) + " "
    '****************************************************************************************************************************
    FraRecibo.Visible = True
    '****************************************************************************************************************************
    ListaRecibo.Clear
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Registro ," + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " ChaveAcesso ," + Chr(13)
    SQL = SQL + " DataInicio ," + Chr(13)
    SQL = SQL + " DataTermino ," + Chr(13)
    SQL = SQL + " TO_CHAR(DataHoraTransmissao,'DD/MM/RR-HH24:MI') AS Transmissao," + Chr(13)
    SQL = SQL + " ProtocoloEnvio " + Chr(13)
    SQL = SQL + " FROM Reinf" + Chr(13)
    SQL = SQL + " WHERE Registro =" + MSqlStr(UCase(Replace(Lista.List(Lista.ListIndex), "-", ""))) + Chr(13)
    SQL = SQL + " AND   DataInicio " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + " AND   DataTermino " + MSqlDatBt(MDataPri(TxtDataInicio), MDataUlt(TxtDataTermino)) + Chr(13)
    SQL = SQL + " AND   ProtocoloEnvio IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   (Registro,ProtocoloEnvio) NOT IN (SELECT NVL(RegistroOrigem,'XX'),NVL(ProtocoloEnvioOrigem,'XX') FROM Reinf WHERE Registro = 'R9000' AND PROTOCOLOENVIO IS NOT NULL)" + Chr(13)
    SQL = SQL + " ORDER BY DataHoraTransmissao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + MLeftSt(TblCons("ProtocoloEnvio"), 26) + " "
            Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
            Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
            Ms = Ms + TblCons("Transmissao") + " "
            ListaRecibo.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If ListaRecibo.ListCount = 0 Then
        '************************************************************************************************************************
        TxtRecibo = ""
        TxtRecibo.Visible = True
        '************************************************************************************************************************
        FraRecibo.Visible = False
        '************************************************************************************************************************
    Else
        '************************************************************************************************************************
        ListaRecibo.SetFocus
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
Private Sub ListaRecibo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        ListaRecibo_DblClick
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        FraRecibo.Visible = False
        Exit Sub
    End If
End Sub
'********************************************************************************************************************************
Private Sub ListaRecibo_DblClick()
    Recibo = ListaRecibo.List(ListaRecibo.ListIndex)
    TxtRecibo = Trim(Left(Recibo, 26))
    TxtDataInicio = Mid(Recibo, 68, 6) + "20" + Mid(Recibo, 74, 2)
    TxtDataTermino = Mid(Recibo, 77, 6) + "20" + Mid(Recibo, 83, 2)
    '****************************************************************************************************************************
    TxtRecibo.Visible = True
    '****************************************************************************************************************************
    FraRecibo.Visible = False
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub ChkR1000_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If ChkR1000.Value = 1 Then
       FraR1000.Visible = True
    Else
       FraR1000.Visible = False
       OptR1000(0).Value = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 1
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Or OptRetificado(2).Value = True Then
       If ChkR1000.Value = 1 Then
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR2010_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR2010.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR2055_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    If ChkR2055.Value = 0 Then
        LblRat.Visible = False
        TxtRat.Visible = False
        LblSenar.Visible = False
        TxtSenar.Visible = False
        LblTipoMovimento.Visible = False
        TxtTipoMovimento.Visible = False
    Else
        LblRat.Visible = True
        TxtRat.Visible = True
        LblSenar.Visible = True
        TxtSenar.Visible = True
        LblTipoMovimento.Visible = True
        TxtTipoMovimento.Visible = True
    End If
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR2055.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
    If ChkR2055.Value = 1 Then
        SQL = " SELECT  SUM (ValorContabil) AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT G.Registro , " + Chr(13)
        SQL = SQL + "              F.FisJur , " + Chr(13)
        SQL = SQL + "              F.CnpjCpf , " + Chr(13)
        SQL = SQL + "              G.ValorContabil , " + Chr(13)
        SQL = SQL + "              G.DocumentoSerie , " + Chr(13)
        SQL = SQL + "              G.Documento , " + Chr(13)
        SQL = SQL + "              G.DocumentoData" + Chr(13)
        SQL = SQL + "       FROM   EstGems G , " + Chr(13)
        SQL = SQL + "              CadFornecedor F" + Chr(13)
        SQL = SQL + "       WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
        SQL = SQL + "       AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
        SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
        SQL = SQL + "       AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
        SQL = SQL + "      ) A" + Chr(13)
        Set TblConsEventoTotal = AbreTabela.SqlSELECT(SQL)
        ValorContabilTotal = MVal(TblConsEventoTotal(0))
        Set TblConsEventoTotal = Nothing
        '****************************************************************************************************************************
        If ValorContabilTotal = 0 Then
           MsgBox "Não Existem Notas de Produtores" + Chr(13) + "gerados no período selecionado.", vbInformation, "Atenção !!!"
           ChkR2055.Value = 0
           Exit Sub
        End If
    End If
End Sub
Private Sub ChkR2098_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR2098.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR2099_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR2099.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR4020_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR4020.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
1000
End Sub
Private Sub ChkR4098_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR4098.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
1000
End Sub
Private Sub ChkR4099_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR4098.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
1000
End Sub
Private Sub ChkR5001_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Or OptRetificado(2).Value = True Then
       If ChkR5001.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
    If ChkR5001.Value = 1 Then
        MsgBox "Sem Definição...", vbInformation, "Atenção !!!"
         ChkR5001.Value = 0
         Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR5001.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR5011_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR1000.Value = 0
    ChkR2010.Value = 0
    ChkR2055.Value = 0
    ChkR2098.Value = 0
    ChkR2099.Value = 0
    ChkR4020.Value = 0
    ChkR4098.Value = 0
    ChkR4099.Value = 0
    ChkR5001.Value = 0
    ChkR9000.Value = 0
    OptRetificado(2).Value = True
    '****************************************************************************************************************************
    If ChkR5011.Value = 1 Then
        CmdGerarValidar.Enabled = False
    Else
        CmdGerarValidar.Enabled = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       If ChkR5011.Value = 1 Then
          ChkR1000.Value = 0
          ChkR2010.Value = 0
          ChkR2055.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkR9000_Click()
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR1000.Value = 0
    ChkR2010.Value = 0
    ChkR2055.Value = 0
    ChkR2098.Value = 0
    ChkR2099.Value = 0
    ChkR4020.Value = 0
    ChkR4098.Value = 0
    ChkR4099.Value = 0
    ChkR5001.Value = 0
    ChkR5011.Value = 0
    '****************************************************************************************************************************
    Lista.Clear
    Lista.AddItem ("R-2010")
    Lista.AddItem ("R-2055")
    Lista.AddItem ("R-4020")
    '****************************************************************************************************************************
    If ChkR9000.Value = 0 Then
        '************************************************************************************************************************
        LblLista.Visible = False
        Lista.Visible = False
        '************************************************************************************************************************
        OptRetificado(0).Value = True
        OptRetificado(1).Visible = True
        '************************************************************************************************************************
        TxtRecibo = ""
        '************************************************************************************************************************
        FraRecibo.Visible = False
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If ChkR9000.Value = 1 Then
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
        LblLista.Visible = True
        Lista.Visible = True
        '************************************************************************************************************************
        OptRetificado(1).Visible = False
        '************************************************************************************************************************
        TxtRecibo = ""
        TxtRecibo.Visible = True
        '************************************************************************************************************************
    End If
   '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkR1000.Value = 0
          ChkR2010.Value = 1
          ChkR2055.Value = 1
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR4020.Value = 0
          ChkR4098.Value = 0
          ChkR4099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
        LblLista.Visible = False
        Lista.Visible = False
        '************************************************************************************************************************
        TxtRecibo = ""
        '************************************************************************************************************************
        FraRecibo.Visible = False
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
        '************************************************************************************************************************
        If ChkR9000.Value = 1 Then
            ChkR1000.Value = 0
            ChkR2010.Value = 0
            ChkR2055.Value = 0
            ChkR2098.Value = 0
            ChkR2099.Value = 0
            ChkR4020.Value = 0
            ChkR4098.Value = 0
            ChkR4099.Value = 0
            ChkR5001.Value = 0
            ChkR5011.Value = 0
            ChkR9000.Value = 1
        End If
    End If
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptRetificado_Click(Index As Integer)
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR1000.Value = 0
    ChkR2010.Value = 0
    ChkR2055.Value = 0
    ChkR2098.Value = 0
    ChkR2099.Value = 0
    ChkR4020.Value = 0
    ChkR4098.Value = 0
    ChkR4099.Value = 0
    ChkR5001.Value = 0
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If Index = 0 Or Index = 2 Then
        ListaLista.ToolTipText = "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
        TxtRecibo = ""
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
        '************************************************************************************************************************
        TxtDataInicio = MDataPri(TblWorkEmp("Data"))
        TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
        '************************************************************************************************************************
    End If
    If Index = 1 Then
        ListaLista.ToolTipText = "Enter ou Duplo Click para Enviar - [Esc] para Sair"
        ChkR2010.Value = 1
        ChkR2055.Value = 1
        ListaLista.Clear
        FraLista.Visible = True
        CmdListar_Click
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
        TxtRecibo.SetFocus
    End If
    If Index = 0 Or Index = 1 Then
        CmdGerarValidar.Enabled = True
        CmdListar.Enabled = True
        LblLista.Visible = False
        Lista.Visible = False
    End If
    If Index = 2 Then
        CmdGerarValidar.Enabled = False
        CmdListar.Enabled = True
        LblLista.Visible = False
        Lista.Visible = False
        '************************************************************************************************************************
        TxtDataInicio = MDataPri(TblWorkEmp("Data"))
        TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdLocalizar_Click()
    Dim Barra As String
   '****************************************************************************************************************************
    On Error GoTo 1000
    TipArq = "Xml"
    CamArq = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\Empresa" + TblWorkEmp("Empresa"), 1)
    '****************************************************************************************************************************
    CdlAbrir.InitDir = GetSetting(appname:=App.Title, section:="ArqXml", Key:=TipArq, Default:=CamArq)
    CdlAbrir.Filter = "Arquivos Xml (*." + TipArq + ") | " + "*." + TipArq + ""
    CdlAbrir.FileName = ""
    CdlAbrir.ShowOpen
    '****************************************************************************************************************************
    NomArq = CdlAbrir.FileName
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then Exit For
    Next A
    SaveSetting appname:=App.Title, section:="ArqXml", Key:=TipArq, setting:=Left(NomArq, A)
    '****************************************************************************************************************************
    If Len(NomArq) = 0 Then TxtArquivo.SetFocus: Exit Sub
    '****************************************************************************************************************************
    PROGRAMA = Mid(NomArq, A)
    Barra = 0
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then
            Barra = Barra + 1
            If Barra = 2 Then
                ArqDes = Right(NomArq, Len(NomArq) - A)
                ArqDes = Mid(Left(ArqDes, Len(ArqDes) - 4), 5)
                Exit For
            End If
        End If
    Next A
    TxtArquivo = NomArq
1000
    CmdImportar.SetFocus
End Sub
Private Sub CmdGerarValidar_Click()
    '****************************************************************************************************************************
    If ChkR1000.Value = 0 And ChkR2010.Value = 0 And ChkR2055.Value = 0 And ChkR2098.Value = 0 And ChkR2099.Value = 0 And ChkR4020.Value = 0 And ChkR4098.Value = 0 And ChkR4099.Value = 0 And ChkR5001.Value = 0 And ChkR5011.Value = 0 And ChkR9000.Value = 0 Then
        MsgBox "Selecione um Registro...", vbInformation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Sequencial = "00001"
    '****************************************************************************************************************************
    If TxtRecibo.Visible = True And TxtRecibo = "" Then
       MsgBox "Informe o Recibo...", vbInformation, "Atenção !!!"
       TxtRecibo.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Lista.Visible = True And Lista.ListIndex < 0 Then
       MsgBox "Informe um registro a Excluir...", vbInformation, "Atenção !!!"
       Lista.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If OptAmbiente(0).Value = True Then
       Ambiente = "2"
       TxtUrl_Comunica = Url_Comunica
       TxtUrl_R2099_Cons = Url_R2099_Cons
       Url_Comunica = Url_Comunica
       Url_R2099_Cons = Url_R2099_Cons
    End If
    If OptAmbiente(1).Value = True Then
        Ambiente = "1"
        TxtUrl_Comunica = Url_ComunicaProd
        TxtUrl_R2099_Cons = Url_R2099_ConsProd
        Url_Comunica = Url_ComunicaProd
        Url_R2099_Cons = Url_R2099_ConsProd
    End If
    '****************************************************************************************************************************
    MovimentoOk = True
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ReinfGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ReinfGemsTmp AS SELECT * FROM ReinfGems WHERE 1 = 2"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkR1000.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R1000.XML", 1): R1000
    If ChkR2010.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R2010.XML", 1): R2010
    If ChkR2055.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R2055.XML", 1): R2055
    If ChkR2098.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R2098.XML", 1): R2098
    If ChkR2099.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R2099.XML", 1): R2099
    If ChkR4020.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R4020.XML", 1): R4020
    If ChkR4098.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R4098.XML", 1): R4098
    If ChkR4099.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R4099.XML", 1): R4099
    If ChkR5001.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R5001.XML", 1): R5001
    If ChkR9000.Value = 1 Then TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\Reinf\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\R9000.XML", 1): R9000
    '****************************************************************************************************************************
    If MovimentoOk = True Then
       TxtRecibo = ""
       MsgBox "Gerado com Sucesso !!!", , "Atenção !!!"
    End If
    If ChkR9000.Value = 1 Then
        '************************************************************************************************************************
        MsgBox "Aguarde o Protocolo de Envio...", vbInformation, "Atenção !!!"
        '************************************************************************************************************************
        Timer1.Enabled = True
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
End Sub
Private Sub R1000()
    Dim Zerar As Boolean
    '****************************************************************************************************************************
    Zerar = False
    '****************************************************************************************************************************
    If OptAmbiente(0) = True Then
        Me.Hide
        Msg = MsgBox("Zerar Base de Teste na Receita ???", vbQuestion + vbYesNo, "Atenção !!!")
        Me.Show: DoEvents
        '************************************************************************************************************************
        If Msg = vbYes Then
           Zerar = True
        End If
    End If
    '****************************************************************************************************************************
    Dim id As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    SoftHouse = "SUPERA TECNOLOGIA EM GESTAO EMPRESARIAL LTDA"
    SoftHouseCnpjCpf = "06041356000150"
    SoftHouseDiretor = "ADRIANO PERES BERNARDES"
    SoftHouseFone = "1635146900"
    SoftHouseEmail = "adm@simus.com.br"
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial     'Chave
    '****************************************************************************************************************************
    MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
            
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
    
   'MXml "    <loteEventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R1000) + ">"
    MXml "                <evtInfoContri id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                                                     '1-Prod 2-Restr
    MXml "                        <procEmi>", "1", "</procEmi>"                                                                                                       '1-Aplicativo Próprio 2-Apl.Governo
    If Zerar = False Then
        MXml "                        <verProc>", "9.04.07", "</verProc>"                                                                                             'Versão
    Else
        MXml "                        <verProc>", "RemoverContribuinte", "</verProc>"
    End If
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                         <tpInsc>", "1", "</tpInsc>"                                                                                                        '1-Cnpj 2-Cpf
    MXml "                         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                                'Somente raiz
    MXml "                    </ideContri>"
    MXml "                    <infoContri>"
    If OptR1000(0).Value = True Then MXml "                       <inclusao>"
    If OptR1000(1).Value = True Then MXml "                       <alteracao>"
    If OptR1000(2).Value = True Then MXml "                       <exclusao>"
    MXml "                           <idePeriodo>"
    MXml "                               <iniValid>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</iniValid>"
   'MXml "                               <fimValid>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</fimValid>"
    MXml "                           </idePeriodo >"
    '****************************************************************************************************************************
    If OptR1000(2).Value = False Then
        MXml "                           <infoCadastro>"
        If Zerar = False Then
            MXml "                               <classTrib>", "99", "</classTrib>"                                                                                   '99-Pessoa Jurídica em Geral
        Else
            MXml "                               <classTrib>", "00", "</classTrib>"
        End If
        MXml "                               <indEscrituracao>", "1", "</indEscrituracao>"                                                                            '0-S/Ecd 1-C/Ecd
        MXml "                               <indDesoneracao >", "0", "</indDesoneracao>"                                                                             '0-Não Aplicado
        MXml "                               <indAcordoIsenMulta>", "0", "</indAcordoIsenMulta>"                                                                      '0-S/Acordo 1-C/Acordo
        MXml "                               <indSitPJ>", "0", "</indSitPJ>"                                                                                          '0-Normal
        MXml "                               <contato>"
        MXml "                                   <nmCtt>", Contabilista, "</nmCtt>"                                                                                   'Responsável
        MXml "                                   <cpfCtt>", ContabilistaCnpjCpf, "</cpfCtt >"
        MXml "                                   <foneFixo>", ContabilistaFone, "</foneFixo>"
        MXml "                                   <email>", ContabilistaEmail, "</email>"
        MXml "                               </contato>"
        MXml "                               <softHouse>"
        MXml "                                   <cnpjSoftHouse>", SoftHouseCnpjCpf, "</cnpjSoftHouse>"                                                               'SoftHouse
        MXml "                                   <nmRazao>", SoftHouse, "</nmRazao>"
        MXml "                                   <nmCont>", SoftHouseDiretor, "</nmCont>"
        MXml "                                   <telefone>", SoftHouseFone, "</telefone>"
        MXml "                                   <email>", SoftHouseEmail, "</email>"
        MXml "                               </softHouse>"
        MXml "                           </infoCadastro>"
    End If
    '****************************************************************************************************************************
    If OptR1000(0).Value = True Then MXml "                       </inclusao>"
    If OptR1000(1).Value = True Then MXml "                       </alteracao>"
    If OptR1000(2).Value = True Then MXml "                       </exclusao>"
    MXml "                    </infoContri>"
    MXml "               </evtInfoContri>"
    MXml "            </Reinf>"
    MXml "        </evento>"
   'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
     MXml "</Reinf>"
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
   'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close #99
    Close #100
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R1000", id
    '****************************************************************************************************************************
End Sub
Private Sub R2010()
    Dim id                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    If OptRetificado(1).Value = False Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " F.CnpjCpf," + Chr(13)
        SQL = SQL + " SUM(G.ValorTotal) AS vlrTotalBruto," + Chr(13)
        SQL = SQL + " SUM(V.Base) AS vlrTotalBaseRet," + Chr(13)
        SQL = SQL + " SUM(V.Imposto) AS vlrTotalRetPrinc" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
        SQL = SQL + "       EstGems G," + Chr(13)
        SQL = SQL + "       CadFornecedor F," + Chr(13)
        SQL = SQL + "       CEP C" + Chr(13)
        SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN('02','04','05')" + Chr(13)
       'SQL = SQL + " AND   SUBSTR(G.Cfop,2)= " + MSqlStr("933") + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   G.TipoGems IN('1','2')" + Chr(13)
        SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
        SQL = SQL + " AND   V.TipoRetencao = 'INSS'" + Chr(13)
        SQL = SQL + " GROUP BY F.CnpjCpf" + Chr(13)
        SQL = SQL + " ORDER BY F.CnpjCpf"
    Else
        SQL = " SELECT * FROM Reinf" + Chr(13)
        SQL = SQL + " WHERE Registro = 'R2010'" + Chr(13)
        SQL = SQL + " AND   ChaveAcesso = " + MSqlStr(Mid(ListaLista.List(ListaLista.ListIndex), 31, 36))
        Set TblConsReinf = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsReinf.EOF) Then
           '********************************************************************************************************************
            Empresa = TblConsReinf("Empresa")
            DataInicio = TblConsReinf("DataInicio")
            DataTermino = TblConsReinf("DataTermino")
            id = TblConsReinf("Id")
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " F.CnpjCpf," + Chr(13)
            SQL = SQL + " SUM(G.ValorTotal) AS vlrTotalBruto," + Chr(13)
            SQL = SQL + " SUM(V.Base) AS vlrTotalBaseRet," + Chr(13)
            SQL = SQL + " SUM(V.Imposto) AS vlrTotalRetPrinc" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
            SQL = SQL + "       EstGems G," + Chr(13)
            SQL = SQL + "       CadFornecedor F," + Chr(13)
            SQL = SQL + "       CEP C" + Chr(13)
            SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(Empresa) + Chr(13)
            SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(Empresa) + Chr(13)
            SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
            SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN('02','04','05')" + Chr(13)
           'SQL = SQL + " AND   SUBSTR(G.Cfop,2)= " + MSqlStr("933") + Chr(13)
            SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   G.TipoGems IN('1','2')" + Chr(13)
            SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   V.TipoRetencao = 'INSS'" + Chr(13)
            SQL = SQL + " AND  (G.DocumentoData,G.DocumentoEmitente,G.Documento,G.DocumentoEspecie,G.DocumentoSerie) IN (SELECT Data,Fornecedor,Documento,DocumentoEspecie,DocumentoSerie FROM ReinfGems WHERE Id = " + MSqlStr(id) + ")" + Chr(13)
            SQL = SQL + " GROUP BY F.CnpjCpf" + Chr(13)
            SQL = SQL + " ORDER BY F.CnpjCpf"
        Else
            If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
        End If
        Set TblConsReinf = Nothing
    End If
    Set TblConsAgrup = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAgrup.EOF) Then
        TblConsAgrup.MoveFirst
        While Not (TblConsAgrup.EOF)
            '********************************************************************************************************************
            MXmlOpen TxtArquivo
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            If UsuarioBanco = "ORACLE" Then
                SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
            End If
            If UsuarioBanco = "PG" Then
                SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
            End If
            SQL = SQL + " G.CodServico," + Chr(13)
            SQL = SQL + " G.ValorTotal," + Chr(13)
            SQL = SQL + " V.Aliquota," + Chr(13)
            SQL = SQL + " V.Base," + Chr(13)
            SQL = SQL + " V.Imposto," + Chr(13)
            SQL = SQL + " G.DocumentoData," + Chr(13)
            SQL = SQL + " G.DocumentoEmitente AS Fornecedor," + Chr(13)
            SQL = SQL + " G.Documento," + Chr(13)
            SQL = SQL + " G.DocumentoEspecie," + Chr(13)
            SQL = SQL + " G.DocumentoSerie," + Chr(13)
            SQL = SQL + " F.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " F.Razao AS Nome," + Chr(13)
            SQL = SQL + " NVL(F.FisJur,'J')AS FisJur," + Chr(13)
            SQL = SQL + " DECODE(F.IeRg,'ISENTO','',F.IeRg)AS IeRg," + Chr(13)
            SQL = SQL + " F.Endereco AS Endereco," + Chr(13)
            SQL = SQL + " F.Numero AS Numero," + Chr(13)
            SQL = SQL + " F.Bairro AS Bairro," + Chr(13)
            SQL = SQL + " C.Pais   AS Pais" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
            SQL = SQL + "       EstGems G," + Chr(13)
            SQL = SQL + "       CadFornecedor F," + Chr(13)
            SQL = SQL + "       CEP C" + Chr(13)
            SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
            SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
            SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN('02','04','05')" + Chr(13)
           'SQL = SQL + " AND   SUBSTR(G.Cfop,2)= " + MSqlStr("933") + Chr(13)
            SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
            SQL = SQL + " AND   F.CnpjCpf = " + MSqlStr(TblConsAgrup("CnpjCpf")) + Chr(13)
            SQL = SQL + " AND   G.TipoGems IN('1','2')" + Chr(13)
            SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
            SQL = SQL + " AND   V.TipoRetencao = 'INSS'" + Chr(13)
            SQL = SQL + " ORDER BY F.CnpjCpf,G.Data,G.Registro"
            Set TblConsGems = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsGems.EOF) Then
                TblConsGems.MoveFirst
                '****************************************************************************************************************
                id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
                '****************************************************************************************************************
                MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
            
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
            
            
            
           'MXml "    <loteEventos>"
                
                
                
                
                
                
                MXml "        <evento Id = " + MChrStr("ID1") + ">"
                MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R2010) + ">"
                MXml "                <evtServTom id = " + MChrStr(id) + ">"
                MXml "                    <ideEvento>"
                If OptRetificado(0).Value = True Then
                    MXml "                        <indRetif>", "1", "</indRetif>"                                                                     '1-Normal 2-Retificacao
                Else
                    MXml "                        <indRetif>", "2", "</indRetif>"
                    MXml "                        <nrRecibo>", TxtRecibo, "</nrRecibo>"
                End If
                MXml "                        <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                         'Periodo Apuração
                MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                         '1-Prod 2-Restr
                MXml "                        <procEmi>", "1", "</procEmi>"                                                                           '1-Aplicativo Próprio 2-Apl.Governo
                MXml "                        <verProc>", "1.3", "</verProc>"                                                                         'Versão
                MXml "                    </ideEvento>"
                MXml "                    <ideContri>"
                MXml "                        <tpInsc>", "1", "</tpInsc>"                                                                         '1-Cnpj 2-Cpf
                MXml "                        <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                'Somente Raiz
                MXml "                    </ideContri>"
                MXml "                    <infoServTom>"
                MXml "                        <ideEstabObra>"
                MXml "                            <tpInscEstab>", "1", "</tpInscEstab>"                                                           '1-Cnpj-4-Cno
                MXml "                            <nrInscEstab>", PFormat(TblConsEmpresa("Cnpj"), "{##############}"), "</nrInscEstab>"           'Cnpj
                MXml "                            <indObra>", "0", "</indObra>"                                                                   '0-Não Obra 1-Contr.Civil Total 2-Contr.Civil Parcial
                MXml "                            <idePrestServ>"
                MXml "                                <cnpjPrestador>", PFormat(TblConsGems("CnpjCpf"), "{##############}"), "</cnpjPrestador>"   'Cnpj
                                                                                                                                                  'Totalbruto
                MXml "                                <vlrTotalBruto>", Trim(PFormat(TblConsAgrup("vlrTotalBruto"), "9999999999#,##")), "</vlrTotalBruto>"
                MXml "                                <vlrTotalBaseRet>", Trim(PFormat(TblConsAgrup("vlrTotalBaseRet"), "9999999999#,##")), "</vlrTotalBaseRet>" 'Totalbaseret
                                                                                                                                                  'Totalretprinc
                MXml "                                <vlrTotalRetPrinc>", Trim(PFormat(TblConsAgrup("vlrTotalRetPrinc"), "9999999999#,##")), "</vlrTotalRetPrinc>"
                MXml "                                <vlrTotalRetAdic>", "0,00", "</vlrTotalRetAdic>"                                            'Totalretadic
                MXml "                                <vlrTotalNRetPrinc>", "0,00", "</vlrTotalNRetPrinc>"                                        'Totalnretprinc
                MXml "                                <vlrTotalNRetAdic>", "0,00", "</vlrTotalNRetAdic>"                                          'Totalnretadic
                If TblConsGems("Aliquota") = 11 Then
                    MXml "                                <indCPRB>", "0", "</indCPRB>"
                Else
                    MXml "                                <indCPRB>", "1", "</indCPRB>"                                                            '0-Não Retenção 11%   1-Sim
                End If
               While Not (TblConsGems.EOF)
                    MXml "                                <nfs>"
                    MXml "                                    <serie>", PFormat(TblConsGems("DocumentoSerie"), "#"), "</serie>"                       'Serie
                    MXml "                                    <numDocto>", TblConsGems("Documento") + CStr(AA), "</numDocto>"                         'Documento
                    MXml "                                    <dtEmissaoNF>", Format(TblConsGems("DocumentoData"), "YYYY-MM-DD"), "</dtEmissaoNF>"    'Documentodata
                    MXml "                                    <vlrBruto>", Trim(PFormat(TblConsGems("ValorTotal"), "9999999999#,##")), "</vlrBruto>"  'Vlrbruto
                    MXml " '                                  <obs>""</obs>"                                                                          'Obs
                    MXml "                                    <infoTpServ>"
                    MXml "                                        <tpServico>", TblConsGems("CodServico"), "</tpServico>"
                   '                                                            100000001 Limpeza,conservação ou zeladoria
                   '                                                            100000002 Vigilância ou segurança
                   '                                                            100000003 Construção civil
                   '                                                            100000004 Serviços de natureza rural
                   '                                                            100000005 Digitação
                   '                                                            100000006 Preparação de dados para processamento
                   '                                                            100000007 Acabamento
                   '                                                            100000008 Embalagem
                   '                                                            100000009 Acondicionamento
                   '                                                            100000010 Cobrança
                   '                                                            100000011 Coleta ou reciclagem de lixo ou de resíduos
                   '                                                            100000012 Copa
                   '                                                            100000013 Hotelaria
                   '                                                            100000014 Corte ou ligação de serviços públicos
                   '                                                            100000015 Distribuição
                   '                                                            100000016 Treinamento e ensino
                   '                                                            100000017 Entrega de contas e de documentos
                   '                                                            100000018 Ligação de medidores
                   '                                                            100000019 Leitura de medidores
                   '                                                            100000020 Manutenção de instalações,de máquinas ou de equipamentos
                   '                                                            100000021 Montagem
                   '                                                            100000022 Operação de máquinas,de equipamentos e de veículos
                   '                                                            100000023 Operação de pedágio ou de terminal de transporte
                   '                                                            100000024 Operação de transporte de passageiros
                   '                                                            100000025 Portaria,recepção ou ascensorista
                   '                                                            100000026 Recepção,triagem ou movimentação de materiais
                   '                                                            100000027 Promoção de vendas ou de eventos
                   '                                                            100000028 Secretaria e expediente
                   '                                                            100000029 Saúde
                   '                                                            100000030 Telefonia ou telemarketing
                   '                                                            100000031 Trabalho temporário na forma da Lei nº 6.019,de janeiro de 1974
                    MXml "                                        <vlrBaseRet>", Trim(PFormat(TblConsGems("Base"), "9999999999#,##")), "</vlrBaseRet>" 'Baseret
                                                                                                                                                      'Retenção
                    MXml "                                        <vlrRetencao>", Trim(PFormat(TblConsGems("Imposto"), "9999999999#,##")), "</vlrRetencao>"
                    MXml "                                        <vlrRetSub>", "0,00", "</vlrRetSub>"                                                'Totalretadic
                    MXml "                                        <vlrNRetPrinc>", "0,00", "</vlrNRetPrinc>"                                          'Vlrnretprinc
                    MXml "                                        <vlrServicos15>", "0,00", "</vlrServicos15>"                                        'Vlrservicos15
                    MXml "                                        <vlrServicos20>", "0,00", "</vlrServicos20>"                                        'Vlrservicos20
                    MXml "                                        <vlrServicos25>", "0,00", "</vlrServicos25>"                                        'Vlrservicos25
                    MXml "                                        <vlrAdicional>", "0,00", "</vlrAdicional>"                                          'Vlradicional
                    MXml "                                        <vlrNRetAdic>", "0,00", "</vlrNRetAdic>"                                            'Vlrnretadic
                    MXml "                                    </infoTpServ>"
                    MXml "                                </nfs>"
                    '************************************************************************************************************
                    '***************************** SÓ MANDAR QUANDO TIVER R1070 *************************************************
                    '************************************************************************************************************
                    MXml "  '                             <infoProcRetPr>"
                    MXml "  '                                 <tpProcRetPrinc></tpProcRetPrinc>"                                                              'Tpprocretprinc
                    MXml "  '                                 <nrProcRetPrinc></nrProcRetPrinc>"                                                              'Nrprocretprinc
                    MXml "  '                                 <codSuspPrinc></codSuspPrinc>"                                                                  'Codsuspprinc
                    MXml "  '                                 <valorPrinc></valorPrinc>"                                                                      'Valorprinc
                    MXml "  '                             </infoProcRetPr>"
                    MXml "  '                             <infoProcRetAd>"
                    MXml "  '                                 <tpProcRetAdic></tpProcRetAdic>"                                                                'Tpprocretadic
                    MXml "  '                                 <nrProcRetAdic></nrProcRetAdic>"                                                                'Nrprocretadic
                    MXml "  '                                 <codSuspAdic></codSuspAdic>"                                                                    'Codsuspadic
                    MXml "  '                                 <valorAdic></valorAdic>"                                                                        'Valoradic
                    MXml "  '                             </infoProcRetAd>"
                    '************************************************************************************************************
                    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ReinfGemsTmp" + Chr(13)
                    SQL = SQL + " (Id,Data,Fornecedor,Documento,DocumentoEspecie,DocumentoSerie)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr("000000000000") + "," + Chr(13)
                    SQL = SQL + MSqlDat(TblConsGems("DocumentoData")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblConsGems("Fornecedor")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblConsGems("Documento")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblConsGems("DocumentoEspecie")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblConsGems("DocumentoSerie")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblConsGems.MoveNext
                    '************************************************************************************************************
                Wend

                    MXml "                            </idePrestServ>"
                    MXml "                        </ideEstabObra>"
                '****************************************************************************************************************
                MXml "                    </infoServTom>"
                MXml "                </evtServTom>"
                MXml "            </Reinf>"
            MXml "        </evento>"
           'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
            MXml "</Reinf>"
            End If
            
            
            '********************************************************************************************************************
            MXmlClose
            '********************************************************************************************************************
            ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
            '********************************************************************************************************************
          'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)

            Open TxtArquivo For Input As #99
            Open ArqTmpXml For Output As #100
            While Not EOF(99)
                Line Input #99, WW
                Print #100, Trim(WW);
            Wend
            Print #100,
            Close
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
            Validar ArqTmpXml, "R2010", id
            '********************************************************************************************************************
            TblConsAgrup.MoveNext
        Wend
    Else
        Screen.MousePointer = 0
        Me.Hide
        MsgBox "Não  há  imposto" + Chr(13) + Chr(13) + "retido neste período ...", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        MovimentoOk = False
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsAgrup = Nothing
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub R2055()
    Dim id                                                                          As String
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '*****************************************************************************************************************************
    If OptRetificado(1).Value = False Then
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_R2055Tmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_R2055Tmp AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Registro , " + Chr(13)
        SQL = SQL + " F.CnpjCpf , " + Chr(13)
        SQL = SQL + " '00000000000000' AS Cpf , " + Chr(13)
        SQL = SQL + " '0' AS TpInscProd , " + Chr(13)
        SQL = SQL + " G.ValorContabil AS ValorContabil," + Chr(13)
        SQL = SQL + " 0 AS ValorFunrural," + Chr(13)
        SQL = SQL + " 0 AS ValorSenar" + Chr(13)
        SQL = SQL + " FROM   EstGems G , " + Chr(13)
        SQL = SQL + "        CadFornecedor F" + Chr(13)
        SQL = SQL + " WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
        SQL = SQL + " AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
        SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
        SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
        
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " ROWID AS Id," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " CnpjCpf" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_R2055Tmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '*********************************************************************************************************************
                SQL = " SELECT" + Chr(13)
                SQL = SQL + " LPAD(TRIM(NVL(REPLACE(REPLACE(REPLACE(Cnpj,'.',''),'-',''),'/',''),0)),14,'0') AS Cnpj," + Chr(13)
                SQL = SQL + " LPAD(TRIM(NVL(REPLACE(REPLACE(REPLACE(Cpf,'.',''),'-',''),'/',''),0)),11,'0')AS Cpf" + Chr(13)
                SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Pessoas" + Chr(13)
                SQL = SQL + " WHERE (LPAD(TRIM(NVL(REPLACE(REPLACE(REPLACE(Cnpj,'.',''),'-',''),'/',''),0)),14,'0') = " + MSqlStr(PFormat(TblCons("CnpjCpf"), "{##############}")) + Chr(13)
                SQL = SQL + "        OR    LPAD(TRIM(NVL(REPLACE(REPLACE(REPLACE(Cpf,'.',''),'-',''),'/',''),0)),14,'0') = " + MSqlStr(PFormat(TblCons("CnpjCpf"), "{##############}")) + Chr(13)
                SQL = SQL + "       )" + Chr(13)
                SQL = SQL + " AND   LPAD(TRIM(NVL(REPLACE(REPLACE(REPLACE(Cpf,'.',''),'-',''),'/',''),0)),11,'0') <> '00000000000'"
                Set TblConsPes = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsPes.EOF) Then
                   Cpf = TblConsPes("Cpf")
                   If MVal(Cpf) <> 0 Then
                      TpInscProd = "2"
                   Else
                      TpInscProd = "1"
                      Cpf = PFormat(TblCons("CnpjCpf"), "{##############}")
                   End If
                Else
                   TpInscProd = "1"
                   Cpf = PFormat(TblCons("CnpjCpf"), "{##############}")
                End If
                Set TblConsPes = Nothing
                '*********************************************************************************************************************
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_R2055Tmp SET" + Chr(13)
                SQL = SQL + " Cpf = " + MSqlStr(Cpf) + "," + Chr(13)
                SQL = SQL + " TpInscProd = " + MSqlStr(TpInscProd) + " " + Chr(13)
                SQL = SQL + " WHERE  ROWID = " + MSqlStr(TblCons("Id"))
                AbreTabela.SqlSELECT (SQL)
                '*********************************************************************************************************************
                
                
                
                '*********************************************************************************************************************
                 SQL = " SELECT" + Chr(13)
                 If UsuarioBanco = "ORACLE" Then
                     SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
                 End If
                 If UsuarioBanco = "PG" Then
                     SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
                 End If
                 SQL = SQL + " SUM(D.Valor) AS ValorFunrural" + Chr(13)
                 SQL = SQL + " FROM   EstGems G , " + Chr(13)
                 SQL = SQL + "        EstGemsDesc D," + Chr(13)
                 SQL = SQL + "        CadFornecedor F" + Chr(13)
                 SQL = SQL + " WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
                 SQL = SQL + " AND    G.Registro = D.Registro" + Chr(13)
                 SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
                 SQL = SQL + " AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
                 SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
                 SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                 SQL = SQL + " AND    G.Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
                 SQL = SQL + " AND    F.CnpjCpf = " + MSqlStr(TblCons("CnpjCpf")) + Chr(13)
                 SQL = SQL + " AND    D.TipoMovimento =  " + MSqlStr(TxtTipoMovimento) + Chr(13)
                 SQL = SQL + " AND    NVL(D.TipoREtencao,0) <> 7" + Chr(13)
                 SQL = SQL + " GROUP BY CnpjCpf"
                 Set TblConsGems = AbreTabela.SqlSELECT(SQL)
                 ValorFunrural = MVal(TblConsGems("ValorFunrural"))
                 Set TblConsGems = Nothing
                 '*********************************************************************************************************************
                '*********************************************************************************************************************
                 SQL = " SELECT" + Chr(13)
                 If UsuarioBanco = "ORACLE" Then
                     SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
                 End If
                 If UsuarioBanco = "PG" Then
                     SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
                 End If
                 SQL = SQL + " SUM(D.Valor) AS ValorSenar" + Chr(13)
                 SQL = SQL + " FROM   EstGems G , " + Chr(13)
                 SQL = SQL + "        EstGemsDesc D," + Chr(13)
                 SQL = SQL + "        CadFornecedor F" + Chr(13)
                 SQL = SQL + " WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
                 SQL = SQL + " AND    G.Registro = D.Registro" + Chr(13)
                 SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
                 SQL = SQL + " AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
                 SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
                 SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                 SQL = SQL + " AND    G.Registro = " + MSqlStr(TblCons("Registro")) + Chr(13)
                 SQL = SQL + " AND    F.CnpjCpf = " + MSqlStr(TblCons("CnpjCpf")) + Chr(13)
                 SQL = SQL + " AND    D.TipoMovimento =  " + MSqlStr(TxtTipoMovimento) + Chr(13)
                 SQL = SQL + " AND    NVL(D.TipoREtencao,0) = 7" + Chr(13)
                 SQL = SQL + " GROUP BY CnpjCpf"
                 Set TblConsGems = AbreTabela.SqlSELECT(SQL)
                 ValorSenar = MVal(TblConsGems("ValorSenar"))
                 Set TblConsGems = Nothing
                 '*********************************************************************************************************************
                 If ValorSenar <> 0 Then
                    kk = kk
                 End If
                
                '*********************************************************************************************************************
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_R2055Tmp SET" + Chr(13)
                SQL = SQL + " ValorFunrural = " + MSqlNum(ValorFunrural) + "," + Chr(13)
                SQL = SQL + " ValorSenar = " + MSqlNum(ValorSenar) + " " + Chr(13)
                SQL = SQL + " WHERE  ROWID = " + MSqlStr(TblCons("Id"))
                AbreTabela.SqlSELECT (SQL)
                '*********************************************************************************************************************
                
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " TpInscProd , " + Chr(13)
        SQL = SQL + " Cpf , " + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + " SUM(ValorFunrural) AS ValorFunrural," + Chr(13)
        SQL = SQL + " SUM(ValorSenar) AS ValorSenar" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_R2055Tmp" + Chr(13)
        SQL = SQL + " GROUP BY Cpf,TpInscProd" + Chr(13)
        SQL = SQL + " ORDER BY Cpf,TpInscProd" + Chr(13)
    Else
        SQL = " SELECT * FROM Reinf" + Chr(13)
        SQL = SQL + " WHERE Registro = 'R2055'" + Chr(13)
        SQL = SQL + " AND   ChaveAcesso = " + MSqlStr(Mid(ListaLista.List(ListaLista.ListIndex), 31, 36))
        Set TblConsReinf = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsReinf.EOF) Then
            '*********************************************************************************************************************
            Empresa = TblConsReinf("Empresa")
            DataInicio = TblConsReinf("DataInicio")
            DataTermino = TblConsReinf("DataTermino")
            id = TblConsReinf("Id")
            '*********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " F.CnpjCpf , " + Chr(13)
            SQL = SQL + " SUM(G.ValorContabil) AS ValorContabil" + Chr(13)
            SQL = SQL + " FROM   EstGems G , " + Chr(13)
            SQL = SQL + "        CadFornecedor F" + Chr(13)
            SQL = SQL + " WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
            SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
            SQL = SQL + " AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
            SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
            SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
            SQL = SQL + " AND  (G.DocumentoData,G.DocumentoEmitente,G.Documento,G.DocumentoEspecie,G.DocumentoSerie) IN (SELECT Data,Fornecedor,Documento,DocumentoEspecie,DocumentoSerie FROM ReinfGems WHERE Id = " + MSqlStr(id) + ")" + Chr(13)
            SQL = SQL + " GROUP BY F.CnpjCpf" + Chr(13)
            SQL = SQL + " ORDER BY F.CnpjCpf"
        Else
            If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
        End If
        Set TblConsReinf = Nothing
    End If
    Set TblConsAgrup = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAgrup.EOF) Then
        TblConsAgrup.MoveFirst
        While Not (TblConsAgrup.EOF)
            '*********************************************************************************************************************
            MXmlOpen TxtArquivo
            '*********************************************************************************************************************
            ValorFunrural = MVal(TblConsAgrup("ValorFunrural"))
            ValorSenar = MVal(TblConsAgrup("ValorSenar"))
            '*********************************************************************************************************************
            If ValorSenar <> 0 Then
               kk = kk
            End If
            '*********************************************************************************************************************
            Cpf = Trim(TblConsAgrup("Cpf"))
            '*********************************************************************************************************************
            TpInscProd = TblConsAgrup("TpInscProd")
            '*********************************************************************************************************************
            id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
            '*********************************************************************************************************************
            MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
            
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
            
            
            
           'MXml "    <loteEventos>"
            MXml "        <evento Id = " + MChrStr("ID1") + ">"
            MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R2055) + ">"
            MXml "                <evtAqProd id = " + MChrStr(id) + ">"
            MXml "                    <ideEvento>"
            If OptRetificado(0).Value = True Then
                MXml "                        <indRetif>", "1", "</indRetif>"                                                                         '1-Normal 2-RetIFIcAcao
            Else
                MXml "                        <indRetif>", "2", "</indRetif>"
                MXml "                        <nrRecibo>", TxtRecibo, "</nrRecibo>"
            End If
            MXml "                        <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                             'Periodo Apuração
            MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                              '1-Prod 2-REstR
            MXml "                        <procEmi>", "1", "</procEmi>"                                                                               '1-Aplicativo Próprio 2-Apl.GOVERNo
            MXml "                        <verProc>", "1.3", "</verProc>"                                                                             'Versão
            If OptRetificado(1).Value = True Then
                MXml "                        <retifS1250>S</retifS1250>"
            End If
            MXml "                    </ideEvento>"
            MXml "                    <ideContri>"
            MXml "                        <tpInsc>", "1", "</tpInsc>"                                                                                 '1-Cnpj 2-Cpf
            MXml "                        <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                        'Somente Raiz
            MXml "                    </ideContri>"
            MXml "                    <infoAquisProd>"
            MXml "                        <ideEstabAdquir>"
            MXml "                            <tpInscAdq>", "1", "</tpInscAdq>"                                                                       '1-Cnpj-4-Cno
            MXml "                            <nrInscAdq>", PFormat(TblConsEmpresa("Cnpj"), "{##############}"), "</nrInscAdq>"                       'Cnpj
            MXml "                            <ideProdutor>"
            MXml "                            <tpInscProd>", TpInscProd, "</tpInscProd>"
            MXml "                            <nrInscProd>", Cpf, "</nrInscProd>"
           'If TpInscProd = "2" Then
           '    MXml "                                <indAquis>1</indAquis>"
           'Else
           '    If Len(TblConsGems("CnpjCpf")) = 11 Then
           '        MXml "                                <indAquis>5</indAquis>"
           '    Else
           '        MXml "                                <indAquis>6</indAquis>"
           '    End If
           'End If
            '*********************************************************************************************************************
            vlrCPDescPR = 0
            vlrRatDescPR = 0
            vlrSenarDesc = 0
            If ValorFunrural <> 0 Then
                If TpInscProd = "1" Then vlrCPDescPR = Round(TblConsAgrup("ValorContabil") * 1.5 / 100, 2)
                If TpInscProd = "2" Then vlrCPDescPR = Round(TblConsAgrup("ValorContabil") * 1.2 / 100, 2)
                vlrRatDescPR = Round(TblConsAgrup("ValorContabil") * MVal(TxtRat) / 100, 2)
                vlrSenarDesc = Round(TblConsAgrup("ValorContabil") * MVal(TxtSenar) / 100, 2)
            End If
            If ValorSenar <> 0 Then
                vlrCPDescPR = 0
                vlrRatDescPR = 0
                vlrSenarDesc = Round(ValorSenar, 2)
            End If
            '*********************************************************************************************************************
            If vlrCPDescPR = 0 And vlrSenarDesc <> 0 Then
                MXml "                                <indOpcCP>S</indOpcCP>"
            End If
            MXml "                               <detAquis>"
            MXml "                                <indAquis>1</indAquis>"
            MXml "                                    <vlrBruto>", Trim(PFormat(TblConsAgrup("ValorContabil"), "9999999999#,##")), "</vlrBruto>"          'Totalbruto
            MXml "                                    <vlrCPDescPR>", Trim(PFormat(vlrCPDescPR, "9999999999#,##")), "</vlrCPDescPR>"                     'Vlrfunrural
            MXml "                                    <vlrRatDescPR>", Trim(PFormat(vlrRatDescPR, "9999999999#,##")), "</vlrRatDescPR>"                  'vlrRatDescPR
            MXml "                                    <vlrSenarDesc>", Trim(PFormat(vlrSenarDesc, "9999999999#,##")), "</vlrSenarDesc>"                  'vlrSenarDesc
            MXml "                               </detAquis>"
            MXml "                           </ideProdutor>"
            MXml "                        </ideEstabAdquir>"
            MXml "                    </infoAquisProd>"
            MXml "                </evtAqProd>"
            MXml "            </Reinf>"
            MXml "        </evento>"
           'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
            MXml "</Reinf>"
            '*********************************************************************************************************************
            MXmlClose
            '********************************************************************************************************************
            ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
           '********************************************************************************************************************
           ' RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
            Open TxtArquivo For Input As #99
            Open ArqTmpXml For Output As #100
            While Not EOF(99)
                Line Input #99, WW
                Print #100, Trim(WW);
            Wend
            Print #100,
            Close
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
            Validar ArqTmpXml, "R2055", id
            '*********************************************************************************************************************
            TblConsAgrup.MoveNext
        Wend
    Else
        Screen.MousePointer = 0
        Me.Hide
        MsgBox "Não  há  imposto" + Chr(13) + Chr(13) + "retido neste período ...", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        MovimentoOk = False
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Set TblConsAgrup = Nothing
    '*****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '*****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '*****************************************************************************************************************************
    Set TblConsContador = Nothing
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
Private Sub R2098()
    Dim id                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    
'****************************************************************************************************************************
id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial     'Chave
'****************************************************************************************************************************
MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
            
            
            
    
   'MXml "    <loteEventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R2098) + ">"

    
    '****************************************************************************************************************************
  ' id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
  ' '****************************************************************************************************************************
  ' MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
  ' MXml "    <loteEventos>"
  ' MXml "        <evento id = " + MChrStr("ID1") + ">"
  ' MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R2098) + ">"
    MXml "                <evtReabreEvPer id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                       <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                      'Periodo Apuração
    MXml "                       <tpAmb>", Ambiente, "</tpAmb>"                                                                                      '1-Prod 2-Restr
    MXml "                       <procEmi>", "1", "</procEmi>"                                                                                        '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                       <verProc>", "1.3", "</verProc>"                                                                                      'Versão
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                        <tpInsc>", "1", "</tpInsc>"                                                                                         '1-Cnpj 2-Cpf
    MXml "                        <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                'Somente Raiz
    MXml "                    </ideContri>"
    MXml "               </evtReabreEvPer>"
    MXml "            </Reinf>"
    MXml "        </evento>"
  ' MXml "    </loteEventos>"
  '  MXml "</Reinf>"
    '****************************************************************************************************************************
    
    
'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
MXml "</Reinf>"
'****************************************************************************************************************************
MXmlClose

    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
    
    
    
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close #99
    Close #100
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R2098", id
    '****************************************************************************************************************************
End Sub
Private Sub R2099()
    Dim id As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial     'Chave
    '****************************************************************************************************************************
    MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
            
            
            
    
   'MXml "    <loteEventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R2099) + ">"
    MXml "                <evtFechaEvPer id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                       <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                     'Periodo Apuração
    MXml "                       <tpAmb>", Ambiente, "</tpAmb>"                                                                                      '1-Prod 2-Restr
    MXml "                       <procEmi>", "1", "</procEmi>"                                                                                       '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                       <verProc>", "1.3", "</verProc>"                                                                                     'Versão
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                       <tpInsc>", "1", "</tpInsc>"                                                                                         '1-Cnpj 2-Cpf
    MXml "                       <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                'Somente raiz
    MXml "                    </ideContri>"
    MXml "                    <ideRespInf>"
    MXml "                       <nmResp>", Contabilista, "</nmResp>"
    MXml "                       <cpfResp>", ContabilistaCnpjCpf, "</cpfResp>"
    MXml "                       <telefone>", ContabilistaFone, "</telefone>"
    MXml "                       <email>", ContabilistaEmail, "</email>"
    MXml "                    </ideRespInf>"
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
    SQL = SQL + "       EstGems G," + Chr(13)
    SQL = SQL + "       CadFornecedor F," + Chr(13)
    SQL = SQL + "       CEP C" + Chr(13)
    SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04','05')" + Chr(13)
   'SQL = SQL + " AND   SUBSTR(G.Cfop,2) = " + MSqlStr("933") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   V.TipoRetencao = 'INSS'" + Chr(13)
    Set TblCons2010 = AbreTabela.SqlSELECT(SQL)
    Reg2010 = TblCons2010(0)
    Set TblCons2010 = Nothing
    '****************************************************************************************************************************
    If Reg2010 <> 0 Then
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM Reinf" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   DataInicio = " + MSqlDat(TxtDataInicio) + Chr(13)
        SQL = SQL + " AND   DataTermino = " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND   Registro = " + MSqlStr("R2010")
        Set TblCons2010 = AbreTabela.SqlSELECT(SQL)
        If TblCons2010.EOF Then
            '*******************************************************************************************************************
            Screen.MousePointer = 0
            '*******************************************************************************************************************
            MsgBox "VERIFIQUE R2010 SEM MOVIMENTO ...", vbInformation, "Atenção !!!"
            '*******************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '*******************************************************************************************************************
        End If
        Set TblCons2010 = Nothing
    End If
    '****************************************************************************************************************************
    Reg2020 = 0
    '****************************************************************************************************************************
    Reg2055 = 0
    '****************************************************************************************************************************
    Reg2070 = 0
    '****************************************************************************************************************************
'''    SQL = " SELECT COUNT(*)" + Chr(13)
'''    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
'''    SQL = SQL + "       EstGems G," + Chr(13)
'''    SQL = SQL + "       CadFornecedor F," + Chr(13)
'''    SQL = SQL + "       CEP C" + Chr(13)
'''    SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
'''    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
'''    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
'''    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04','05')" + Chr(13)
'''    SQL = SQL + " AND   SUBSTR(G.Cfop,2) = " + MSqlStr("933") + Chr(13)
'''    SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
'''    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
'''    SQL = SQL + " AND   G.Cfop <>'9999'" + Chr(13)
'''    SQL = SQL + " AND   V.TipoRetencao IN('PIS','COFINS','IRRF','CSLL')" + Chr(13)
'''    Set TblCons2070 = AbreTabela.SqlSELECT(SQL)
'''    Reg2070 = TblCons2070(0)
'''    Set TblCons2070 = Nothing
'''    '****************************************************************************************************************************
'''    If Reg2070 <> 0 Then
'''        SQL = " SELECT *" + Chr(13)
'''        SQL = SQL + " FROM Reinf" + Chr(13)
'''        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''        SQL = SQL + " AND   DataInicio = " + MsqlDat(TxtDataInicio) + Chr(13)
'''        SQL = SQL + " AND   DataTermino = " + MsqlDat(TxtDataTermino)
'''        SQL = SQL + " AND   Registro = " + MSqlStr("R2070")
'''        Set TblCons2070 = AbreTabela.SqlSELECT(SQL)
'''        If TblCons2070.EOF Then
'''            '*******************************************************************************************************************
'''            Screen.MousePointer = 0
'''            '*******************************************************************************************************************
'''            MsgBox "VERIFIQUE R2070 SEM MOVIMENTO ...", vbInformation, "Atenção !!!"
'''            '*******************************************************************************************************************
'''            Screen.MousePointer = vbHourglass
'''            '*******************************************************************************************************************
'''        End If
'''    End If



'        SQL = " SELECT  SUM (ValorContabil) AS ValorContabil" + Chr(13)
'        SQL = SQL + " FROM (" + Chr(13)
'        SQL = SQL + "       SELECT G.Registro , " + Chr(13)
'        SQL = SQL + "              F.FisJur , " + Chr(13)
'        SQL = SQL + "              F.CnpjCpf , " + Chr(13)
'        SQL = SQL + "              G.ValorContabil , " + Chr(13)
'        SQL = SQL + "              G.DocumentoSerie , " + Chr(13)
'        SQL = SQL + "              G.Documento , " + Chr(13)
'        SQL = SQL + "              G.DocumentoData" + Chr(13)
'        SQL = SQL + "       FROM   EstGems G , " + Chr(13)
'        SQL = SQL + "              CadFornecedor F" + Chr(13)
'        SQL = SQL + "       WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
'        SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
'        SQL = SQL + "       AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
'        SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
'        SQL = SQL + "       AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'        SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
'        SQL = SQL + "      ) A" + Chr(13)
'        Set TblConsEventoTotal = AbreTabela.SqlSELECT(SQL)
'        ValorContabilTotal = MVal(TblConsEventoTotal(0))
'        Set TblConsEventoTotal = Nothing


    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM Reinf" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataInicio = " + MSqlDat(TxtDataInicio) + Chr(13)
    SQL = SQL + " AND   DataTermino = " + MSqlDat(TxtDataTermino)
    SQL = SQL + " AND   Registro = " + MSqlStr("Reg2055")
    Set TblConsReg2055 = AbreTabela.SqlSELECT(SQL)
    Reg2055 = TblConsReg2055(0)
    Set TblConsReg2055 = Nothing

    '****************************************************************************************************************************
    If Reg2010 = 0 Then Reg2010_SN = "N" Else Reg2010_SN = "S"
    If Reg2020 = 0 Then Reg2020_SN = "N" Else Reg2020_SN = "S"
    If Reg2055 = 0 Then Reg2055_SN = "N" Else Reg2055_SN = "S"
    '****************************************************************************************************************************
    
    '*********************************************************************************************************************
    'PROCESSO - 259731
    '*********************************************************************************************************************
   'SQL = " SELECT" + Chr(13)
   'SQL = SQL + " SUM(D.Valor) AS ValorSenar" + Chr(13)
   'SQL = SQL + " FROM   EstGems G , " + Chr(13)
   'SQL = SQL + "        EstGemsDesc D," + Chr(13)
   'SQL = SQL + "        CadFornecedor F" + Chr(13)
   'SQL = SQL + " WHERE  G.DocumentoEmitente = F.Codigo" + Chr(13)
   'SQL = SQL + " AND    G.Registro = D.Registro" + Chr(13)
   'SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
   'SQL = SQL + " AND    SUBSTR(G.RegFiscal, 2, 1) = 'R'" + Chr(13)
   'SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
   'SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
   'SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
   'SQL = SQL + " AND    D.TipoMovimento =  " + MSqlStr(TxtTipoMovimento) + Chr(13)
   'SQL = SQL + " AND    NVL(D.TipoREtencao,0) = 7" + Chr(13)
   'Set TblConsGems = AbreTabela.SqlSELECT(SQL)
   'ValorSenar = MVal(TblConsGems("ValorSenar"))
   'Set TblConsGems = Nothing
   ''*********************************************************************************************************************
   'If ValorSenar <> 0 Then
   '   Reg2055_SN = "S"
   'End If
    '*********************************************************************************************************************
    SQL = " SELECT * FROM   Reinf" + Chr(13)
    SQL = SQL + " WHERE Registro = 'R2055'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataTermino = " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   ProtocoloEnvio IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   Id IN (SELECT Id_origem" + Chr(13)
    SQL = SQL + "              FROM   Reinf_retorno" + Chr(13)
    SQL = SQL + "              WHERE Registro = 'R2055'" + Chr(13)
    SQL = SQL + "              AND   INSTR (UPPER(MENSAGEMRESULTADO),UPPER('Sucesso')) <> 0" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + " AND   Situacao = '1'" + Chr(13)
    Set TblConsR2055 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsR2055.EOF) Then
       Reg2055_SN = "S"
    End If
    Set TblConsR2055 = Nothing
   '*********************************************************************************************************************
    RegMov = Format(TblWorkEmp("Data"), "YYYY-MM")
    '*********************************************************************************************************************
    MXml "                    <infoFech>"
    MXml "                        <evtServTm>", Reg2010_SN, "</evtServTm>"
    MXml "                        <evtServPr>", Reg2020_SN, "</evtServPr>"
    MXml "                        <evtAssDespRec>", "N", "</evtAssDespRec>"
    MXml "                        <evtAssDespRep>", "N", "</evtAssDespRep>"
    MXml "                        <evtComProd>", "N", "</evtComProd>"
    MXml "                        <evtCPRB>", "N", "</evtCPRB>"
    MXml "                        <evtAquis>", Reg2055_SN, "</evtAquis>"
    MXml "                    </infoFech>"
    MXml "                </evtFechaEvPer>"
    MXml "            </Reinf>"
    MXml "        </evento>"
   'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
    MXml "</Reinf>"
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
   'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
               
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close #99
    Close #100
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R2099", id
    '****************************************************************************************************************************
End Sub
Private Sub R4020()
    Dim id                                                                          As String
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '*****************************************************************************************************************************
'    SQL = " SELECT" + Chr(13)
'    SQL = SQL + " FORNECEDOR ," + Chr(13)
'    SQL = SQL + " CODIGO," + Chr(13)
'    SQL = SQL + " DOCUMENTOCNPJCPF                                                                                  AS CnpjCpf," + Chr(13)
'    SQL = SQL + " UF," + Chr(13)
'    SQL = SQL + " NATREND," + Chr(13)
'    SQL = SQL + " TIPOMOVIMENTO," + Chr(13)
'
'    SQL = SQL + " MAX(DATA)                                                                                         AS DATA," + Chr(13)
'    SQL = SQL + " MAX(DATAPAGAMENTO)                                                                                AS DATAPAGAMENTO," + Chr(13)
'    SQL = SQL + " MAX(VALORCONTABIL)                                                                                AS ValorTotal," + Chr(13)
'
'    SQL = SQL + " MAX(VLRBASEAGREG)                                                                                 AS VLRBASEAGREG," + Chr(13)
'    SQL = SQL + " SUM(VLRAGREG)                                                                                     AS VLRAGREG," + Chr(13)
'
'    SQL = SQL + " SUM(VLRBASEIR)                                                                                    AS VLRBASEIR," + Chr(13)
'    SQL = SQL + " SUM(VLRIR)                                                                                        AS VLRIR," + Chr(13)
'    SQL = SQL + " SUM(VLRBASECSLL)                                                                                  AS VLRBASECSLL," + Chr(13)
'    SQL = SQL + " SUM(VLRCSLL)                                                                                      AS VLRCSLL," + Chr(13)
'    SQL = SQL + " SUM(VLRBASECOFINS)                                                                                AS VLRBASECOFINS," + Chr(13)
'    SQL = SQL + " SUM(VLRCOFINS)                                                                                    AS VLRCOFINS," + Chr(13)
'    SQL = SQL + " SUM(VLRBASEPP)                                                                                    AS VLRBASEPP," + Chr(13)
'    SQL = SQL + " SUM(VLRPP)                                                                                        AS VLRPP" + Chr(13)
'    SQL = SQL + " FROM (" + Chr(13)
'    SQL = SQL + "       SELECT" + Chr(13)
'    SQL = SQL + "       V.NUMDOC ," + Chr(13)
'    SQL = SQL + "       V.FORNECEDOR ," + Chr(13)
'    SQL = SQL + "       P.CODIGO," + Chr(13)
'    SQL = SQL + "       G.DOCUMENTOCNPJCPF," + Chr(13)
'    SQL = SQL + "       C.UF," + Chr(13)
'
'    SQL = SQL + "       T.REINF4020NATREND                                                                                 AS NATREND," + Chr(13)
'
'    SQL = SQL + "       G.TIPOMOVIMENTO                                                                                    AS TIPOMOVIMENTO," + Chr(13)
'
'    SQL = SQL + "       V.DATA," + Chr(13)
'    SQL = SQL + "       NVL(V.DATAPAGAMENTO,V.DATA)                                                                        AS DATAPAGAMENTO," + Chr(13)
'    SQL = SQL + "       G.VALORCONTABIL," + Chr(13)
'
'
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'CSRF',V.BASE,0))                                                           AS VLRBASEAGREG," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'CSRF',V.IMPOSTO,0))                                                        AS VLRAGREG," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'IRRF',V.BASE,0))                                                           AS VLRBASEIR," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'IRRF',V.IMPOSTO,0))                                                        AS VLRIR," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'CSLL',V.BASE,0))                                                           AS VLRBASECSLL," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'CSLL',V.IMPOSTO,0))                                                        AS VLRCSLL," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'COFINS',V.BASE,0))                                                         AS VLRBASECOFINS," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'COFINS',V.IMPOSTO,0))                                                      AS VLRCOFINS," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'PIS',V.BASE,0))                                                            AS VLRBASEPP," + Chr(13)
'    SQL = SQL + "       (DECODE(V.TIPORETENCAO,'PIS',V.IMPOSTO,0))                                                         AS VLRPP" + Chr(13)
'
'    SQL = SQL + "       FROM   " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES V," + Chr(13)
'
'    SQL = SQL + "             CODPESSOAS P," + Chr(13)
'    SQL = SQL + "             ESTGEMS G," + Chr(13)
'    SQL = SQL + "             CADFORNECEDOR F," + Chr(13)
'    SQL = SQL + "             CEP C," + Chr(13)
'    SQL = SQL + "             CADTIPOMOVIMENTO T" + Chr(13)
'    SQL = SQL + "       WHERE  P.TIPO = 'FOR'" + Chr(13)
'    SQL = SQL + "       AND    P.PESSOAS = V.FORNECEDOR" + Chr(13)
'    SQL = SQL + "       AND    G.DOCUMENTOEMITENTE = P.CODIGO" + Chr(13)
'    SQL = SQL + "       AND    TO_NUMBER(SUBSTR(G.REGFISCAL,3)) = V.CHAVEREGISTRO" + Chr(13)
'    SQL = SQL + "       AND    F.CODIGO = P.CODIGO" + Chr(13)
'    SQL = SQL + "       AND    C.CODIGO = F.CEP" + Chr(13)
'    SQL = SQL + "       AND    T.CODIGO = G.TIPOMOVIMENTO" + Chr(13)
'    SQL = SQL + "       AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'    SQL = SQL + "       AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'    SQL = SQL + "       AND   G.SituacaoDocFiscal NOT IN('02','04','05')" + Chr(13)
'    SQL = SQL + "       AND   V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
'    SQL = SQL + "       AND   G.TipoGems IN('1','2')" + Chr(13)
'    SQL = SQL + "       AND   G.Cfop <>'9999'" + Chr(13)
'    SQL = SQL + "       AND   V.TipoRetencao IN('PIS','COFINS','IRRF','CSLL','CSRF')" + Chr(13)
'
'
'    SQL = SQL + "    -- AND   v.fornecedor = 3129" + Chr(13)
'
'    SQL = SQL + "      ) B" + Chr(13)
'    SQL = SQL + " GROUP BY" + Chr(13)
'    SQL = SQL + " FORNECEDOR ," + Chr(13)
'    SQL = SQL + " CODIGO," + Chr(13)
'    SQL = SQL + " DOCUMENTOCNPJCPF," + Chr(13)
'    SQL = SQL + " UF," + Chr(13)
'    SQL = SQL + " NATREND," + Chr(13)
'    SQL = SQL + " TIPOMOVIMENTO" + Chr(13)
'    SQL = SQL + " ORDER BY DOCUMENTOCNPJCPF,NATREND" + Chr(13)




SQL = " SELECT FORNECEDOR," + Chr(13)
SQL = SQL + "        CODIGO," + Chr(13)
SQL = SQL + "        CNPJCPF," + Chr(13)
SQL = SQL + "        UF," + Chr(13)
SQL = SQL + "        NATREND," + Chr(13)
SQL = SQL + "        TIPOMOVIMENTO," + Chr(13)
SQL = SQL + "        MAX(DATA) AS DATA," + Chr(13)
SQL = SQL + "        MAX(DATAPAGAMENTO) AS DATAPAGAMENTO," + Chr(13)
SQL = SQL + "        SUM(VALORTOTAL) AS VALORTOTAL," + Chr(13)
SQL = SQL + "        SUM(VLRBASEAGREG) AS VLRBASEAGREG," + Chr(13)
SQL = SQL + "        SUM(VLRAGREG) AS VLRAGREG," + Chr(13)
SQL = SQL + "        SUM(VLRBASEIR) AS VLRBASEIR," + Chr(13)
SQL = SQL + "        SUM(VLRIR) AS VLRIR," + Chr(13)
SQL = SQL + "        SUM(VLRBASECSLL) AS VLRBASECSLL," + Chr(13)
SQL = SQL + "        SUM(VLRCSLL) AS VLRCSLL," + Chr(13)
SQL = SQL + "        SUM(VLRBASECOFINS) AS VLRBASECOFINS," + Chr(13)
SQL = SQL + "        SUM(VLRCOFINS) AS VLRCOFINS," + Chr(13)
SQL = SQL + "        SUM(VLRBASEPP) AS VLRBASEPP," + Chr(13)
SQL = SQL + "        SUM(VLRPP) AS VLRPP" + Chr(13)
SQL = SQL + "   FROM (SELECT NUMDOC," + Chr(13)
SQL = SQL + "                FORNECEDOR," + Chr(13)
SQL = SQL + "                CODIGO," + Chr(13)
SQL = SQL + "                DOCUMENTOCNPJCPF AS CnpjCpf," + Chr(13)
SQL = SQL + "                UF," + Chr(13)
SQL = SQL + "                NATREND," + Chr(13)
SQL = SQL + "                TIPOMOVIMENTO," + Chr(13)
SQL = SQL + "                MAX(DATA) AS DATA," + Chr(13)
SQL = SQL + "                MAX(DATAPAGAMENTO) AS DATAPAGAMENTO," + Chr(13)
SQL = SQL + "                VALORCONTABIL AS ValorTotal," + Chr(13)
SQL = SQL + "                MAX(VLRBASEAGREG) AS VLRBASEAGREG," + Chr(13)
SQL = SQL + "                SUM(VLRAGREG) AS VLRAGREG," + Chr(13)
SQL = SQL + "                SUM(VLRBASEIR) AS VLRBASEIR," + Chr(13)
SQL = SQL + "                SUM(VLRIR) AS VLRIR," + Chr(13)
SQL = SQL + "                SUM(VLRBASECSLL) AS VLRBASECSLL," + Chr(13)
SQL = SQL + "                SUM(VLRCSLL) AS VLRCSLL," + Chr(13)
SQL = SQL + "                SUM(VLRBASECOFINS) AS VLRBASECOFINS," + Chr(13)
SQL = SQL + "                SUM(VLRCOFINS) AS VLRCOFINS," + Chr(13)
SQL = SQL + "                SUM(VLRBASEPP) AS VLRBASEPP," + Chr(13)
SQL = SQL + "                SUM(VLRPP) AS VLRPP" + Chr(13)
SQL = SQL + "           FROM (SELECT V.NUMDOC," + Chr(13)
SQL = SQL + "                        V.FORNECEDOR," + Chr(13)
SQL = SQL + "                        P.CODIGO," + Chr(13)
SQL = SQL + "                        G.DOCUMENTOCNPJCPF," + Chr(13)
SQL = SQL + "                        C.UF," + Chr(13)
SQL = SQL + "                        T.REINF4020NATREND AS NATREND," + Chr(13)
SQL = SQL + "                        G.TIPOMOVIMENTO AS TIPOMOVIMENTO," + Chr(13)
SQL = SQL + "                        V.DATA," + Chr(13)
SQL = SQL + "                        NVL(V.DATAPAGAMENTO, V.DATA) AS DATAPAGAMENTO," + Chr(13)
SQL = SQL + "                        G.VALORCONTABIL," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'CSRF', V.BASE, 0)) AS VLRBASEAGREG," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'CSRF', V.IMPOSTO, 0)) AS VLRAGREG," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'IRRF', V.BASE, 0)) AS VLRBASEIR," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'IRRF', V.IMPOSTO, 0)) AS VLRIR," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'CSLL', V.BASE, 0)) AS VLRBASECSLL," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'CSLL', V.IMPOSTO, 0)) AS VLRCSLL," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'COFINS', V.BASE, 0)) AS VLRBASECOFINS," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'COFINS', V.IMPOSTO, 0)) AS VLRCOFINS," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'PIS', V.BASE, 0)) AS VLRBASEPP," + Chr(13)
SQL = SQL + "                        (DECODE(V.TIPORETENCAO, 'PIS', V.IMPOSTO, 0)) AS VLRPP" + Chr(13)
SQL = SQL + "                   FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES V," + Chr(13)
SQL = SQL + "                        CODPESSOAS                      P," + Chr(13)
SQL = SQL + "                        ESTGEMS                         G," + Chr(13)
SQL = SQL + "                        CADFORNECEDOR                   F," + Chr(13)
SQL = SQL + "                        CEP                             C," + Chr(13)
SQL = SQL + "                        CADTIPOMOVIMENTO                T" + Chr(13)
SQL = SQL + "                  WHERE P.TIPO = 'FOR'" + Chr(13)
SQL = SQL + "                    AND P.PESSOAS = V.FORNECEDOR" + Chr(13)
SQL = SQL + "                    AND G.DOCUMENTOEMITENTE = P.CODIGO" + Chr(13)
SQL = SQL + "                    AND TO_NUMBER(SUBSTR(G.REGFISCAL, 3)) = V.CHAVEREGISTRO" + Chr(13)
SQL = SQL + "                    AND F.CODIGO = P.CODIGO" + Chr(13)
SQL = SQL + "                    AND C.CODIGO = F.CEP" + Chr(13)
SQL = SQL + "                    AND T.CODIGO = G.TIPOMOVIMENTO" + Chr(13)
SQL = SQL + "                    AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                    AND G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                    AND G.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
SQL = SQL + "                    AND V.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
SQL = SQL + "                    AND G.TipoGems IN ('1', '2')" + Chr(13)
SQL = SQL + "                    AND G.Cfop <> '9999'" + Chr(13)
SQL = SQL + "                    AND V.TipoRetencao IN" + Chr(13)
SQL = SQL + "                        ('PIS', 'COFINS', 'IRRF', 'CSLL', 'CSRF')) B" + Chr(13)
SQL = SQL + "          GROUP BY NUMDOC," + Chr(13)
SQL = SQL + "                   FORNECEDOR," + Chr(13)
SQL = SQL + "                   CODIGO," + Chr(13)
SQL = SQL + "                   DOCUMENTOCNPJCPF," + Chr(13)
SQL = SQL + "                   UF," + Chr(13)
SQL = SQL + "                   NATREND," + Chr(13)
SQL = SQL + "                   TIPOMOVIMENTO," + Chr(13)
SQL = SQL + "                   VALORCONTABIL)" + Chr(13)
SQL = SQL + "  GROUP BY FORNECEDOR, CODIGO, CNPJCPF, UF, NATREND, TIPOMOVIMENTO" + Chr(13)
SQL = SQL + "  ORDER BY CNPJCPF, NATREND" + Chr(13)











    Set TblConsGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsGems.EOF) Then
        TblConsGems.MoveFirst
        Ms = ""
        MsTp = 0
        While Not (TblConsGems.EOF)
            If MNull(TblConsGems("NatRend")) = "" Then
                Ms = Ms + TblConsGems("TipoMovimento") + " "
                MsTp = MsTp + 1
                If MsTp > 4 Then
                    Ms = Ms + Chr(13)
                    MsTp = 0
                End If
            End If
            TblConsGems.MoveNext
        Wend
        '*************************************************************************************************************************
        If Ms <> "" Then
            MsgBox "VINCULAR NAT.RENDIMENTO" + Chr(13) + "AO(S) TIPO(S) MOVIMENTO(S)" + Chr(13) + Chr(13) + Ms, vbExclamation, "Atenção !!!"
            Screen.MousePointer = 0
            MovimentoOk = False
            Close
            Exit Sub
        End If
        '*************************************************************************************************************************
        TblConsGems.MoveFirst
        '*************************************************************************************************************************
        Ac = ""
        '*************************************************************************************************************************
        While Not (TblConsGems.EOF)
            If Ac <> TblConsGems("CnpjCpf") Then
                If Ac <> "" Then
                    MXml "                        </ideBenef>"
                    MXml "                    </ideEstab>"
                    MXml "                </evtRetPJ>"
                    MXml "            </Reinf>"
                    MXml "        </evento>"
                    MXml "    </eventos>"
                    MXml "  </envioLoteEventos>"
                    MXml "</Reinf>"
                    '*****************************************************************************************************************************
                    MXmlClose
                    '*****************************************************************************************************************************
                   'Sleep (15000) ' TEMPO DE 15 SEGUNDOS CADA XML POIS NAO ESTA DANDO TEMPO DE VOLTAR O ARQUIVO DE RETORNO
                    '*****************************************************************************************************************************
                    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
                    '*****************************************************************************************************************************
                   'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
                    '*****************************************************************************************************************************
                    Open TxtArquivo For Input As #99
                    Open ArqTmpXml For Output As #100
                    While Not EOF(99)
                        Line Input #99, WW
                        Print #100, Trim(WW);
                    Wend
                    Print #100,
                    Close
                    '*****************************************************************************************************************************
                    Validar ArqTmpXml, "R4020", id
                    '*****************************************************************************************************************************
                End If
                '*****************************************************************************************************************************
                MXmlOpen TxtArquivo
                '*****************************************************************************************************************************
                'Chave
                '************************************************************************************************************************
                id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
                '************************************************************************************************************************
                MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
                MXml "  <envioLoteEventos>"
                MXml "    <ideContribuinte>"
                MXml "      <tpInsc>1</tpInsc>"
                MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
                MXml "    </ideContribuinte>"
                
                MXml "    <eventos>"
                MXml "        <evento Id = " + MChrStr("ID1") + ">"
                MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R4020) + ">"
                MXml "                <evtRetPJ id = " + MChrStr(id) + ">"
                MXml "                    <ideEvento>"
                If OptRetificado(0).Value = True Then
                    MXml "                        <indRetif>", "1", "</indRetif>"                                                                             '1-Normal 2-Retificacao
                Else
                    MXml "                        <indRetif>", "2", "</indRetif>"
                    MXml "                        <nrRecibo>", TxtRecibo, "</nrRecibo>"
                End If
                MXml "                         <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                'Periodo Apuração
                MXml "                         <tpAmb>", Ambiente, "</tpAmb>"                                                                                 '1-Prod 2-Restr
                MXml "                         <procEmi>", "1", "</procEmi>"                                                                                  '1-Aplicativo Próprio 2-Apl.Governo
                MXml "                         <verProc>", "1.3", "</verProc>"                                                                                'Versão
                MXml "                    </ideEvento>"
                MXml "                    <ideContri>"
                MXml "                         <tpInsc>", "1", "</tpInsc>"                                                                                    '1-Cnpj 2-Cpf
                MXml "                         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                           'Somente Raiz
                MXml "                    </ideContri>"
                
                MXml "                    <ideEstab>"
                MXml "                         <tpInscEstab>", "1", "</tpInscEstab>"                                                                          '1-Cnpj 2-Cpf
                MXml "                         <nrInscEstab>", PFormat(TblConsEmpresa("Cnpj"), "{##############}"), "</nrInscEstab>"                           'Cnpj
                '************************************************************************************************************************
                MXml "                        <ideBenef>"
                If MVal(Replace(TblConsGems("CnpjCpf"), ".", "")) <> 0 Then
                   MXml "                            <cnpjBenef>", PFormat(TblConsGems("CnpjCpf"), "{##############}"), "</cnpjBenef>"                   'Cnpj
                Else
                   MXml "                            <nmBenef>", TblConsGems("Nome"), "</nmBenef>"                                                       '0-Nome Fornecedor
                End If
                Ac = TblConsGems("CnpjCpf")
            End If
            MXml "                            <idePgto>"
            MXml "                                 <natRend>", TblConsGems("NatRend"), "</natRend>"
            MXml "                                 <observ></observ>"
            MXml "                                 <infoPgto>"
            MXml "                                     <dtFG>", Format(TblConsGems("DataPagamento"), "YYYY-MM-DD"), "</dtFG>"                         'DTPagto
            MXml "                                     <vlrBruto>", Trim(PFormat(TblConsGems("ValorTotal"), "9999999999#,##")), "</vlrBruto>"         'VlrTotalPagamento
            '*********************************************************************************************************************
            MXml "                                     <retencoes>"
            If MVal(TblConsGems("VlrIR")) <> 0 Then
                MXml "                                         <vlrBaseIR>", Trim(PFormat(TblConsGems("VlrBaseIR"), "9999999999#,##")), "</vlrBaseIR>"    'VlrBaseIr
                MXml "                                         <vlrIR>", Trim(PFormat(TblConsGems("VlrIR"), "9999999999#,##")), "</vlrIR>"                'VlrIr
            End If
            '*********************************************************************************************************************
            '************************************** AGREGADO *********************************************************************
            '*********************************************************************************************************************
            If Chk4020Agregado.Value = False Then
                If MVal(TblConsGems("VlrCSLL")) <> 0 Then
                    MXml "                                         <vlrBaseCSLL>", Trim(PFormat(TblConsGems("VlrBaseCSLL"), "9999999999#,##")), "</vlrBaseCSLL>" 'Vlrbasecsll
                    MXml "                                         <vlrCSLL>", Trim(PFormat(TblConsGems("VlrCSLL"), "9999999999#,##")), "</vlrCSLL>"          'VlrCsll
                End If
                If MVal(TblConsGems("VlrCOFINS")) <> 0 Then
                    MXml "                                         <vlrBaseCofins>", Trim(PFormat(TblConsGems("VlrBaseCOFINS"), "9999999999#,##")), "</vlrBaseCofins>" 'Vlrbasecofins
                    MXml "                                         <vlrCofins>", Trim(PFormat(TblConsGems("VlrCOFINS"), "9999999999#,##")), "</vlrCofins>"    'VlrCofins
                End If
                If MVal(TblConsGems("VlrPP")) <> 0 Then
                    MXml "                                         <vlrBasePP>", Trim(PFormat(TblConsGems("VlrBasePP"), "9999999999#,##")), "</vlrBasePP>"    'VlrBasePp
                    MXml "                                         <vlrPP>", Trim(PFormat(TblConsGems("VlrPP"), "9999999999#,##")), "</vlrPP>"                'VlrPp
                End If
            Else
                If MVal(TblConsGems("VlrBaseAgReg")) <> 0 Then
                    MXml "                                         <vlrBaseAgreg>", Trim(PFormat(TblConsGems("VlrBaseAgReg"), "9999999999#,##")), "</vlrBaseAgreg>" 'vlrBaseAgreg
                    MXml "                                         <vlrAgreg>", Trim(PFormat(TblConsGems("VlrAgReg"), "9999999999#,##")), "</vlrAgreg>"          'vlrAgreg
                End If
            End If
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            MXml "                                     </retencoes>"
            MXml "                                 </infoPgto>"
            MXml "                            </idePgto>"
            TblConsGems.MoveNext
        Wend
        MXml "                        </ideBenef>"
        MXml "                    </ideEstab>"
        MXml "                </evtRetPJ>"
        MXml "            </Reinf>"
        MXml "        </evento>"
        MXml "    </eventos>"
        MXml "  </envioLoteEventos>"
        MXml "</Reinf>"
    Else
        Screen.MousePointer = 0
        Me.Hide
        MsgBox "Não  há  imposto" + Chr(13) + Chr(13) + "retido neste período ...", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        MovimentoOk = False
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '*****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '*****************************************************************************************************************************
    MXmlClose
    '*****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '*****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '*****************************************************************************************************************************
    Set TblConsContador = Nothing
    '*****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '*****************************************************************************************************************************
   'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
    '*****************************************************************************************************************************
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Validar ArqTmpXml, "R4020", id
    '*****************************************************************************************************************************
End Sub
Private Sub R4098()
    Dim id                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    '************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
    '************************************************************************************************************************
    MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
    MXml "  <envioLoteEventos>"
    MXml "    <ideContribuinte>"
    MXml "      <tpInsc>1</tpInsc>"
    MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
    MXml "    </ideContribuinte>"
    MXml "    <eventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R4098) + ">"
    MXml "                <evtFech id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                         <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                'Periodo Apuração
    MXml "                         <tpAmb>", Ambiente, "</tpAmb>"                                                                                 '1-Prod 2-Restr
    MXml "                         <procEmi>", "1", "</procEmi>"                                                                                  '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                         <verProc>", "1.3", "</verProc>"                                                                                'Versão
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                         <tpInsc>", "1", "</tpInsc>"                                                                                    '1-Cnpj 2-Cpf
    MXml "                         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                           'Somente Raiz
    MXml "                    </ideContri>"
    MXml "                    <ideRespInf>"
    MXml "                         <nmResp>", Contabilista, "</nmResp>"                                                                           'Responsável
    MXml "                         <cpfResp>", ContabilistaCnpjCpf, "</cpfResp >"
    MXml "                         <telefone>", ContabilistaFone, "</telefone>"
    MXml "                         <email>", ContabilistaEmail, "</email>"
    MXml "                    </ideRespInf>"
     '************************************************************************************************************************
     SQL = " SELECT COUNT(*)" + Chr(13)
     SQL = SQL + " FROM reinf" + Chr(13)
     SQL = SQL + " WHERE Registro = '4010'" + Chr(13)
     SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
     SQL = SQL + " AND   DataInicio " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     SQL = SQL + " AND   DataTermino " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     Set TblCons4010 = AbreTabela.SqlSELECT(SQL)
     If TblCons4010(0) = 0 Then
        Regs_4010 = "N"
     Else
        Regs_4010 = "S"
     End If
     Set TblCons4010 = Nothing
     '************************************************************************************************************************
     SQL = " SELECT COUNT(*)" + Chr(13)
     SQL = SQL + " FROM reinf" + Chr(13)
     SQL = SQL + " WHERE Registro = '4020'" + Chr(13)
     SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
     SQL = SQL + " AND   DataInicio " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     SQL = SQL + " AND   DataTermino " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     Set TblCons4020 = AbreTabela.SqlSELECT(SQL)
     If TblCons4020(0) = 0 Then
        Regs_4020 = "N"
     Else
        Regs_4020 = "S"
     End If
     Set TblCons4020 = Nothing
     '************************************************************************************************************************
     MXml "                    <infoFech>"
    'MXml "                         <evtRetPF>", Regs_4010, "</evtRetPF>"
    'MXml "                         <evtRetPJ>", Regs_4020, "</evtRetPJ>"
    'MXml "                         <evtPgtosNId>", "N", "</evtPgtosNId>"
     MXml "                         <fechRet>", "1", "</fechRet>"
     MXml "                    </infoFech>"
    '************************************************************************************************************************
    MXml "                </evtFech>"
    MXml "            </Reinf>"
    MXml "        </evento>"
    MXml "    </eventos>"
    MXml "  </envioLoteEventos>"
    MXml "</Reinf>"
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R4099", id
    '****************************************************************************************************************************
End Sub

Private Sub R4099()
    Dim id                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    '************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial
    '************************************************************************************************************************
    MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
    MXml "  <envioLoteEventos>"
    MXml "    <ideContribuinte>"
    MXml "      <tpInsc>1</tpInsc>"
    MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
    MXml "    </ideContribuinte>"
    MXml "    <eventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R4099) + ">"
    MXml "                <evtFech id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                         <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                'Periodo Apuração
    MXml "                         <tpAmb>", Ambiente, "</tpAmb>"                                                                                 '1-Prod 2-Restr
    MXml "                         <procEmi>", "1", "</procEmi>"                                                                                  '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                         <verProc>", "1.3", "</verProc>"                                                                                'Versão
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                         <tpInsc>", "1", "</tpInsc>"                                                                                    '1-Cnpj 2-Cpf
    MXml "                         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                           'Somente Raiz
    MXml "                    </ideContri>"
    MXml "                    <ideRespInf>"
    MXml "                         <nmResp>", Contabilista, "</nmResp>"                                                                           'Responsável
    MXml "                         <cpfResp>", ContabilistaCnpjCpf, "</cpfResp >"
    MXml "                         <telefone>", ContabilistaFone, "</telefone>"
    MXml "                         <email>", ContabilistaEmail, "</email>"
    MXml "                    </ideRespInf>"
     '************************************************************************************************************************
     SQL = " SELECT COUNT(*)" + Chr(13)
     SQL = SQL + " FROM reinf" + Chr(13)
     SQL = SQL + " WHERE Registro = '4010'" + Chr(13)
     SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
     SQL = SQL + " AND   DataInicio " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     SQL = SQL + " AND   DataTermino " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     Set TblCons4010 = AbreTabela.SqlSELECT(SQL)
     If TblCons4010(0) = 0 Then
        Regs_4010 = "N"
     Else
        Regs_4010 = "S"
     End If
     Set TblCons4010 = Nothing
     '************************************************************************************************************************
     SQL = " SELECT COUNT(*)" + Chr(13)
     SQL = SQL + " FROM reinf" + Chr(13)
     SQL = SQL + " WHERE Registro = '4020'" + Chr(13)
     SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
     SQL = SQL + " AND   DataInicio " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     SQL = SQL + " AND   DataTermino " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
     Set TblCons4020 = AbreTabela.SqlSELECT(SQL)
     If TblCons4020(0) = 0 Then
        Regs_4020 = "N"
     Else
        Regs_4020 = "S"
     End If
     Set TblCons4020 = Nothing
     '************************************************************************************************************************
     MXml "                    <infoFech>"
    'MXml "                         <evtRetPF>", Regs_4010, "</evtRetPF>"
    'MXml "                         <evtRetPJ>", Regs_4020, "</evtRetPJ>"
    'MXml "                         <evtPgtosNId>", "N", "</evtPgtosNId>"
     MXml "                         <fechRet>", "0", "</fechRet>"
     MXml "                    </infoFech>"
    '************************************************************************************************************************
    MXml "                </evtFech>"
    MXml "            </Reinf>"
    MXml "        </evento>"
    MXml "    </eventos>"
    MXml "  </envioLoteEventos>"
    MXml "</Reinf>"
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R4099", id
    '****************************************************************************************************************************
End Sub
Private Sub R5001()
    Dim id As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial        'Chave
    '****************************************************************************************************************************
   'MXml "<?xml version=" + MChrStr("1.0") + " encoding=" + MChrStr("UTF-8") + "?" + ">"
   'MXml "<Reinf xmlns=" + MChrStr("http://sped.fazenda.gov.br/") + ">"
   'MXml "    <Body>"
   'MXml "        <ReceberLoteServico>"
   'MXml "            <loteEventos>"
    MXml "                 <Reinf xmlns=" + MChrStr(TxtUrl_Lote) + ">"
    MXml "                        <evento id = " + MChrStr("ID1") + ">"
    MXml "                            <Reinf xmlns = " + MChrStr(TxtUrl_R5001) + ">"
    MXml "                               <evtTotal>"
    MXml "                                    <Id>" + MChrStr(id) + "</Id>"
    MXml "                                    <ideEvento>"
    MXml "                                       <perApur>", Format(TblWorkEmp("Data"), "YYYY-MM"), "</perApur>"                                                                    'Periodo Apuração
    MXml "                                       <tpAmb>", Ambiente, "</tpAmb>"                                                                                                    '1-Prod 2-Restr
    MXml "                                       <procEmi>", "1", "</procEmi>"                                                                                                      '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                                       <verProc>", "1.3", "</verProc>"                                                                                                    'Versão
    MXml "                                    </ideEvento>"
    MXml "                                   <ideContri>"
    MXml "                                       <tpInsc>", "1", "</tpInsc>"                                                                                                    '1-Cnpj 2-Cpf
    MXml "                                       <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                           'Somente raiz
    MXml "                                   </ideContri>"
    '****************************************************************************************************************************
    MXml "                                        <ideRecRetorno>"
    MXml "                                            <ideStatus>"
    MXml "                                                <cdRetorno></cdRetorno>"
    MXml "                                                <descRetorno></descRetorno>"
    MXml "                                                <regOcorrs>"
    MXml "                                                    <tpOcorr></tpOcorr>"
    MXml "                                                    <localErroAviso></localErroAviso>"
    MXml "                                                    <codResp></codResp>"
    MXml "                                                    <dscResp></dscResp>"
    MXml "                                                </regOcorrs>"
    MXml "                                            </ideStatus>"
    MXml "                                        </ideRecRetorno>"
    MXml "                                        <infoRecEv>"
    MXml "                                            <nrProtEntr></nrProtEntr>"
    MXml "                                            <dhProcess></dhProcess>"
    MXml "                                            <tpEv></tpEv>"
    MXml "                                            <idEv></idEv>"
    MXml "                                            <hash></hash>"
    MXml "                                        </infoRecEv>"
    MXml "                                        <infoTotal>"
    MXml "                                            <nrRecArqBase></nrRecArqBase>"
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + " F.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " F.Razao AS Nome," + Chr(13)
    SQL = SQL + " NVL(F.FisJur,'J') AS FisJur," + Chr(13)
    SQL = SQL + " DECODE(F.IeRg,'ISENTO','',F.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + " SUM(G.ValorTotal) AS ValorTotal," + Chr(13)
    SQL = SQL + " SUM(V.Base) AS Base," + Chr(13)
    SQL = SQL + " SUM(V.Imposto) AS Imposto" + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_RETENCOES" + Link + " V," + Chr(13)
    SQL = SQL + "       EstGems G," + Chr(13)
    SQL = SQL + "       CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE G.RegFiscal = 'EE'||LPAD(V.ChaveRegistro,8,'0')" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.SituacaoDocFiscal NOT IN ('02', '04','05')" + Chr(13)
   'SQL = SQL + " AND   SUBSTR(G.Cfop,2) = " + MSqlStr("933") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
    SQL = SQL + " AND   G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   V.TipoRetencao = 'INSS'" + Chr(13)
    SQL = SQL + " GROUP BY " + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000'))," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      F.CnpjCpf," + Chr(13)
    End If
    SQL = SQL + " F.Codigo," + Chr(13)
    SQL = SQL + " F.Razao," + Chr(13)
    SQL = SQL + " NVL(F.FisJur,'J')," + Chr(13)
    SQL = SQL + " DECODE(F.IeRg,'ISENTO','',F.IeRg)" + Chr(13)
    Set TblConsGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsGems.EOF) Then
        While Not (TblConsGems.EOF)
            TblConsGems.MoveFirst
            MXml "                                            <RTom>"
            MXml "                                                <cnpjPrestador>", PFormat(TblConsGems("CnpjCpf"), "{##############}"), "</cnpjPrestador>"
            MXml "                                                <vlrTotalBaseRet>", Trim(PFormat(TblConsGems("ValorTotal"), "9999999999#,##")), "</vlrTotalBaseRet>"
            MXml "                                                <infoCRTom>"
            MXml "                                                    <CRTom>", "1141-06", "</CRTom>"
            MXml "                                                    <vlrCRTom>", Trim(PFormat(TblConsGems("Imposto"), "9999999999#,##")), "</vlrCRTom>"
            MXml "                                                    <vlrCRTomSusp>", Trim(PFormat(0, "9999999999#,##")), "</vlrCRTomSusp>"
            MXml "                                                </infoCRTom>"
            MXml "                                            </RTom>"
            MXml "                                            <RPrest>"
            MXml "                                                <tpInscTomador></tpInscTomador>"
            MXml "                                                <nrInscTomador></nrInscTomador>"
            MXml "                                                <vlrTotalBaseRet></vlrTotalBaseRet>"
            MXml "                                                <vlrTotalRetPrinc></vlrTotalRetPrinc>"
            MXml "                                                <vlrTotalRetAdic></vlrTotalRetAdic>"
            MXml "                                                <vlrTotalNRetPrinc></vlrTotalNRetPrinc>"
            MXml "                                                <vlrTotalNRetAdic></vlrTotalNRetAdic>"
            MXml "                                            </RPrest>"
            MXml "                                            <RRecRepAD>"
            MXml "                                                <cnpjAssocDesp></cnpjAssocDesp>"
            MXml "                                                <vlrTotalRep></vlrTotalRep>"
            MXml "                                                <CRRecRepAD></CRRecRepAD>"
            MXml "                                                <vlrCRRecRepAD></vlrCRRecRepAD>"
            MXml "                                                <vlrCRRecRepADSusp></vlrCRRecRepADSusp>"
            MXml "                                            </RRecRepAD>"
            MXml "                                            <RComl>"
            MXml "                                                <CRComl></CRComl>"
            MXml "                                                <vlrCRComl></vlrCRComl>"
            MXml "                                                <vlrCRComlSusp></vlrCRComlSusp>"
            MXml "                                            </RComl>"
            MXml "                                            <RCPRB>"
            MXml "                                                <CRCPRB></CRCPRB>"
            MXml "                                                <vlrCRCPRB></vlrCRCPRB>"
            MXml "                                                <vlrCRCPRBSusp></vlrCRCPRBSusp>"
            MXml "                                            </RCPRB>"
            MXml "                                            <RRecEspetDesp>"
            MXml "                                                <CRRecEspetDesp></CRRecEspetDesp>"
            MXml "                                                <vlrReceitaTotal></vlrReceitaTotal>"
            MXml "                                                <vlrCRRecEspetDesp></vlrCRRecEspetDesp>"
            MXml "                                                <vlrCRRecEspetDespSusp></vlrCRRecEspetDespSusp>"
            MXml "                                            </RRecEspetDesp>"
            TblConsGems.MoveNext
        Wend
        '************************************************************************************************************************
        MXml "                                        </infoTotal>"
        '************************************************************************************************************************
        MXml "                               </evtTotal>"
        MXml "                           </Reinf>"
        MXml "                    </evento>"
        MXml "                </Reinf>"
       'MXml "            </loteEventos>"
       'MXml "        </ReceberLoteServico>"
       'MXml "    </Body>"
       'MXml "</Reinf>"
    End If
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R5001", id
    '****************************************************************************************************************************
End Sub
Private Sub R9000()
    Dim id As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    SoftHouse = "SUPERA TECNOLOGIA EM GESTAO EMPRESARIAL LTDA"
    SoftHouseCnpjCpf = "06041356000150"
    SoftHouseDiretor = "ADRIANO PERES BERNARDES"
    SoftHouseFone = "1635146900"
    SoftHouseEmail = "adm@simus.com.br"
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial     'Chave
    '****************************************************************************************************************************
    MXml "<Reinf xmlns=" + MChrStr(TxtUrl_Lote_Ass) + ">"
            
MXml "  <envioLoteEventos>"
MXml "    <ideContribuinte>"
MXml "      <tpInsc>1</tpInsc>"
MXml "      <nrInsc>" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "</nrInsc>"
MXml "    </ideContribuinte>"

MXml "    <eventos>"
    
   'MXml "    <loteEventos>"
    MXml "        <evento Id = " + MChrStr("ID1") + ">"
    MXml "            <Reinf xmlns = " + MChrStr(TxtUrl_R9000) + ">"
    MXml "                <evtExclusao id = " + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                                                     '1-Prod 2-Restr
    MXml "                        <procEmi>", "1", "</procEmi>"                                                                                                       '1-Aplicativo Próprio 2-Apl.Governo
    MXml "                        <verProc>", "9.04.07", "</verProc>"                                                                                                 'Versão
    MXml "                    </ideEvento>"
    MXml "                    <ideContri>"
    MXml "                         <tpInsc>", "1", "</tpInsc>"                                                                                                        '1-Cnpj 2-Cpf
    MXml "                         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                                'Somente raiz
    MXml "                    </ideContri>"
    MXml "                    <infoExclusao>"
    MXml "                          <tpEvento>", Lista.List(Lista.ListIndex), "</tpEvento>"                                                                            'TipoEvento
    MXml "                          <nrRecEvt>", TxtRecibo, "</nrRecEvt>"                                                                                              'NumeroRecibo
    MXml "                          <perApur>", Format(TxtDataTermino, "YYYY-MM"), "</perApur>"                                                                        'Perido da Apuração
    MXml "                    </infoExclusao>"
    MXml "               </evtExclusao>"
    MXml "            </Reinf>"
    MXml "        </evento>"
   'MXml "    </loteEventos>"
MXml "    </eventos>"
MXml "  </envioLoteEventos>"
     MXml "</Reinf>"
     '*********************************************************************************************************************
     MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
   'RetVal = Shell("Notepad.Exe " + TxtArquivo, vbMaximizedFocus)
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close #99
    Close #100
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "R9000", id
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Timer1_Timer()
    '****************************************************************************************************************************
    SQL = "DELETE ReInfGems WHERE ID IN (SELECT ID FROM Reinf WHERE ProtocoloEnvio IS NULL)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE Reinf WHERE  Registro = 'R9000' AND  ProtocoloEnvioOrigem IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM Reinf" + Chr(13)
    SQL = SQL + " WHERE  ProtocoloEnvio IN (SELECT ProtocoloEnvioOrigem FROM Reinf WHERE  Registro = 'R9000' AND ProtocoloEnvio IS NOT NULL)" + Chr(13)
    SQL = SQL + " AND    ID IN (SELECT ID FROM ReInfGems)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Set TblConsoK = AbreTabela.SqlSELECT(SQL)
    Qtd = TblConsoK(0)
    Set TblConsoK = Nothing
    '****************************************************************************************************************************
    If Qtd = 0 Then Exit Sub
    '****************************************************************************************************************************
    SQL = "DELETE ReInfGems WHERE ID IN (SELECT ID FROM Reinf" + Chr(13)
    SQL = SQL + "                        WHERE  ProtocoloEnvio IN (SELECT ProtocoloEnvioOrigem FROM Reinf WHERE  Registro = 'R9000' AND ProtocoloEnvio IS NOT NULL)" + Chr(13)
    SQL = SQL + "                        AND    ID IN (SELECT ID FROM ReInfGems)" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Timer1.Enabled = False
    '****************************************************************************************************************************
    MsgBox "Protocolo de Envio R9000 - Recebido ...", vbInformation, "Atenção !!!"
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Validar(ByVal ArqTmpXml As String, ByVal Registro As String, ByVal ChaveAcesso As String)
    Dim Xml As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT L.Codigo" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".Loja" + Link + " L, VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE L.NumeroLoja = TO_NUMBER(V.Empresa)" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLoja = AbreTabela.SqlSELECT(SQL)
    Loja = TblConsLoja("Codigo")
    Set TblConsLoja = Nothing
    '****************************************************************************************************************************
    Open ArqTmpXml For Input As #99
    Line Input #99, Xml
    Close
    '****************************************************************************************************************************
    If Registro = "R9000" Then
       ProtocoloEnvioOrigem = TxtRecibo
       RegistroOrigem = Trim(Replace(Lista.List(Lista.ListIndex), "-", ""))
    Else
       ProtocoloEnvioOrigem = ""
       RegistroOrigem = ""
    End If
    '****************************************************************************************************************************
    id = PSqlRegTimer(12)
    '****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = "DECLARE"
        SQL = SQL + " V_Clob Clob := '" + Xml + "';" + Chr(13)
        SQL = SQL + " BEGIN " + Chr(13)
        SQL = SQL + " INSERT INTO Reinf (" + Chr(13)
        SQL = SQL + "   Id                     ," + Chr(13)
        SQL = SQL + "   Empresa                ," + Chr(13)
        SQL = SQL + "   TpAmb                  ," + Chr(13)
        SQL = SQL + "   DataInicio             ," + Chr(13)
        SQL = SQL + "   DataTermino            ," + Chr(13)
        SQL = SQL + "   Registro               ," + Chr(13)
        SQL = SQL + "   Loja                   ," + Chr(13)
        SQL = SQL + "   ChaveAcesso            ," + Chr(13)
        SQL = SQL + "   Xml                    ," + Chr(13)
        SQL = SQL + "   Protocoloenvio         ," + Chr(13)
        SQL = SQL + "   Situacao               ," + Chr(13)
        SQL = SQL + "   XmlResultado           ," + Chr(13)
        SQL = SQL + "   CodigoResultado        ," + Chr(13)
        SQL = SQL + "   NumeroTentativasAcesso ," + Chr(13)
        SQL = SQL + "   DataHoraRecebimento    ," + Chr(13)
        SQL = SQL + "   DataHoraTransmissao    ," + Chr(13)
        SQL = SQL + "   MensagemResultado      ," + Chr(13)
        SQL = SQL + "   Certificado            ," + Chr(13)
        SQL = SQL + "   CertificadoServidor    ," + Chr(13)
        SQL = SQL + "   TipoAcao               ," + Chr(13)
        SQL = SQL + "   JustificativaEnvio     ," + Chr(13)
        SQL = SQL + "   ProtocoloRetorno       ," + Chr(13)
        SQL = SQL + "   Numlote                ," + Chr(13)
        SQL = SQL + "   VersaoLayOut           ," + Chr(13)
        SQL = SQL + "   Qtd_Maxtenta           ," + Chr(13)
        SQL = SQL + "   Tipo_Envio             ," + Chr(13)
        SQL = SQL + "   StatusEmail            ," + Chr(13)
        SQL = SQL + "   EmailDestinatario      ," + Chr(13)
        SQL = SQL + "   Mensagememail          ," + Chr(13)
        SQL = SQL + "   Assuntoemail           ," + Chr(13)
        SQL = SQL + "   ContaEmail             ," + Chr(13)
        SQL = SQL + "   Qtd_Maxtentaemail      ," + Chr(13)
        SQL = SQL + "   NumeroTentativasEmail  ," + Chr(13)
        SQL = SQL + "   Prioridade             ," + Chr(13)
        SQL = SQL + "   UrlComunicacao         ," + Chr(13)
        SQL = SQL + "   UrlComunicacaoRetorno  ," + Chr(13)
        SQL = SQL + "   ProtocoloEnvioOrigem   ," + Chr(13)
        SQL = SQL + "   RegistroOrigem         ," + Chr(13)
        SQL = SQL + "   ModoTransmissao        )" + Chr(13)
        SQL = SQL + "   VALUES                 (" + Chr(13)
        SQL = SQL + MSqlStr(id) + "," + Chr(13)                                                      ' Id
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                   ' Empresa
        SQL = SQL + MSqlNum(Ambiente) + "," + Chr(13)                                                ' TpAmb
        SQL = SQL + MSqlDat(TxtDataInicio) + "," + Chr(13)                                           ' DataInicio
        SQL = SQL + MSqlDat(TxtDataTermino) + "," + Chr(13)                                          ' DataTermino
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                                ' Registro
        SQL = SQL + MSqlNum(Loja) + "," + Chr(13)                                                    ' Loja
        SQL = SQL + MSqlStr(ChaveAcesso) + "," + Chr(13)                                             ' ChaveAcesso
        SQL = SQL + " V_Clob" + "," + Chr(13)                                                        ' Xml
        SQL = SQL + MSqlStr("") + "," + Chr(13)                                                      ' Protocoloenvio
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Situacao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' XmlResultado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CodigoResultado
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasAcesso
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' DataHoraRecebimento
        SQL = SQL + "SYSDATE" + "," + Chr(13)                                                        ' DataHoraTransmissao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' MensagemResultado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Certificado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CertificadoServidor
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' TipoAcao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' JustificativaEnvio
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ProtocoloRetorno
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Numlote
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' VersaoLayOut
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtenta
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Tipo_Envio
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' StatusEmail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' EmailDestinatario
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Mensagememail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Assuntoemail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ContaEmail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtentaemail
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasEmail
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Prioridade
       'If Registro = "R4020" Or Registro = "R4098" Or Registro = "R4099" Then
            SQL = SQL + MSqlStr(TxtUrl_Comunica_Ass) + "," + Chr(13)                                 ' UrlComunicacao
            SQL = SQL + MSqlStr(TxtUrl_R2099_ConsProd_Ass) + "," + Chr(13)                           ' UrlComunicacaoRetorno
       'Else
       '    SQL = SQL + MSqlStr(Url_Comunica) + "," + Chr(13)
       '    SQL = SQL + MSqlStr(UrlComunicacaoRetorno) + "," + Chr(13)
       'End If
        SQL = SQL + MSqlStr(ProtocoloEnvioOrigem) + "," + Chr(13)                                    ' ProtocoloEnvioOrigem
        SQL = SQL + MSqlStr(RegistroOrigem) + "," + Chr(13)                                          ' RegistroOrigem
       'If Registro = "R4020" Or Registro = "R4098" Or Registro = "R4099" Then
           SQL = SQL + MSqlStr("1") + ")" + Chr(13)                                                  ' ModoTransmissao
       'Else
       '   SQL = SQL + MSqlStr("0") + ")" + Chr(13)
       'End If
        SQL = SQL + ";"
        SQL = SQL + "END;"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
  
    If UsuarioBanco = "PG" Then
        SQL = "do $$" + Chr(13)
        SQL = SQL + " DECLARE"
        SQL = SQL + " V_Clob text := '" + Xml + "';" + Chr(13)
        SQL = SQL + " BEGIN " + Chr(13)
        SQL = SQL + " INSERT INTO Reinf (" + Chr(13)
        SQL = SQL + "   Id                     ," + Chr(13)
        SQL = SQL + "   Empresa                ," + Chr(13)
        SQL = SQL + "   TpAmb                  ," + Chr(13)
        SQL = SQL + "   DataInicio             ," + Chr(13)
        SQL = SQL + "   DataTermino            ," + Chr(13)
        SQL = SQL + "   Registro               ," + Chr(13)
        SQL = SQL + "   Loja                   ," + Chr(13)
        SQL = SQL + "   ChaveAcesso            ," + Chr(13)
        SQL = SQL + "   Xml                    ," + Chr(13)
        SQL = SQL + "   Protocoloenvio         ," + Chr(13)
        SQL = SQL + "   Situacao               ," + Chr(13)
        SQL = SQL + "   XmlResultado           ," + Chr(13)
        SQL = SQL + "   CodigoResultado        ," + Chr(13)
        SQL = SQL + "   NumeroTentativasAcesso ," + Chr(13)
        SQL = SQL + "   DataHoraRecebimento    ," + Chr(13)
        SQL = SQL + "   DataHoraTransmissao    ," + Chr(13)
        SQL = SQL + "   MensagemResultado      ," + Chr(13)
        SQL = SQL + "   Certificado            ," + Chr(13)
        SQL = SQL + "   CertificadoServidor    ," + Chr(13)
        SQL = SQL + "   TipoAcao               ," + Chr(13)
        SQL = SQL + "   JustificativaEnvio     ," + Chr(13)
        SQL = SQL + "   ProtocoloRetorno       ," + Chr(13)
        SQL = SQL + "   Numlote                ," + Chr(13)
        SQL = SQL + "   VersaoLayOut           ," + Chr(13)
        SQL = SQL + "   Qtd_Maxtenta           ," + Chr(13)
        SQL = SQL + "   Tipo_Envio             ," + Chr(13)
        SQL = SQL + "   StatusEmail            ," + Chr(13)
        SQL = SQL + "   EmailDestinatario      ," + Chr(13)
        SQL = SQL + "   Mensagememail          ," + Chr(13)
        SQL = SQL + "   Assuntoemail           ," + Chr(13)
        SQL = SQL + "   ContaEmail             ," + Chr(13)
        SQL = SQL + "   Qtd_Maxtentaemail      ," + Chr(13)
        SQL = SQL + "   NumeroTentativasEmail  ," + Chr(13)
        SQL = SQL + "   Prioridade             ," + Chr(13)
        SQL = SQL + "   UrlComunicacao         ," + Chr(13)
        SQL = SQL + "   UrlComunicacaoRetorno  ," + Chr(13)
        SQL = SQL + "   ProtocoloEnvioOrigem   ," + Chr(13)
        SQL = SQL + "   RegistroOrigem         ," + Chr(13)
        SQL = SQL + "   ModoTransmissao        )" + Chr(13)
        SQL = SQL + "   VALUES                 (" + Chr(13)
        SQL = SQL + MSqlStr(id) + "," + Chr(13)                                                      ' Id
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                   ' Empresa
        SQL = SQL + MSqlNum(Ambiente) + "," + Chr(13)                                                ' TpAmb
        SQL = SQL + MSqlDat(TxtDataInicio) + "," + Chr(13)                                           ' DataInicio
        SQL = SQL + MSqlDat(TxtDataTermino) + "," + Chr(13)                                          ' DataTermino
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                                ' Registro
        SQL = SQL + MSqlNum(Loja) + "," + Chr(13)                                                    ' Loja
        SQL = SQL + MSqlStr(ChaveAcesso) + "," + Chr(13)                                             ' ChaveAcesso
        SQL = SQL + " V_Clob" + "," + Chr(13)                                                        ' Xml
        SQL = SQL + MSqlStr("") + "," + Chr(13)                                                      ' Protocoloenvio
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Situacao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' XmlResultado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CodigoResultado
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasAcesso
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' DataHoraRecebimento
        SQL = SQL + "SYSDATE" + "," + Chr(13)                                                        ' DataHoraTransmissao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' MensagemResultado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Certificado
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CertificadoServidor
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' TipoAcao
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' JustificativaEnvio
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ProtocoloRetorno
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Numlote
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' VersaoLayOut
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtenta
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Tipo_Envio
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' StatusEmail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' EmailDestinatario
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Mensagememail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Assuntoemail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ContaEmail
        SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtentaemail
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasEmail
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Prioridade
       'If Registro = "R4020" Or Registro = "R4098" Or Registro = "R4099" Then
            SQL = SQL + MSqlStr(TxtUrl_Comunica_Ass) + "," + Chr(13)                                 ' UrlComunicacao
            SQL = SQL + MSqlStr(TxtUrl_R2099_ConsProd_Ass) + "," + Chr(13)                           ' UrlComunicacaoRetorno
       'Else
       '    SQL = SQL + MSqlStr(Url_Comunica) + "," + Chr(13)
       '    SQL = SQL + MSqlStr(UrlComunicacaoRetorno) + "," + Chr(13)
       'End If
        SQL = SQL + MSqlStr(ProtocoloEnvioOrigem) + "," + Chr(13)                                    ' ProtocoloEnvioOrigem
        SQL = SQL + MSqlStr(RegistroOrigem) + "," + Chr(13)                                          ' RegistroOrigem
       'If Registro = "R4020" Or Registro = "R4098" Or Registro = "R4099" Then
           SQL = SQL + MSqlStr("1") + ")" + Chr(13)                                                  ' ModoTransmissao
       'Else
       '   SQL = SQL + MSqlStr("0") + ")" + Chr(13)
       'End If
        SQL = SQL + ";" + Chr(13)
        SQL = SQL + "END;" + Chr(13)
        SQL = SQL + "$$"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ReinfGemsTmp SET" + Chr(13)
    SQL = SQL + " Id = " + MSqlStr(id)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ReinfGems SELECT * FROM " + "T" + UsuarioCodigo + "_ReinfGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    NewArq = Left(TxtArquivo, Len(TxtArquivo) - Len(MRight(TxtArquivo, "\")))
    Name TxtArquivo As id + ".Xml"
    '****************************************************************************************************************************
    Sequencial = PFormat(Sequencial + 1, "#####")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdListar_Click()
    If OptRetificado(0).Value = True Or OptRetificado(1).Value = True Then
        '************************************************************************************************************************
        Registro = "("
        If ChkR1000.Value = 1 Then Registro = Registro + MSqlStr("R1000") + ","
        If ChkR2010.Value = 1 Then Registro = Registro + MSqlStr("R2010") + ","
        If ChkR2055.Value = 1 Then Registro = Registro + MSqlStr("R2055") + ","
        If ChkR2098.Value = 1 Then Registro = Registro + MSqlStr("R2098") + ","
        If ChkR2099.Value = 1 Then Registro = Registro + MSqlStr("R2099") + ","
        If ChkR4020.Value = 1 Then Registro = Registro + MSqlStr("R4020") + ","
        If ChkR4098.Value = 1 Then Registro = Registro + MSqlStr("R4098") + ","
        If ChkR4099.Value = 1 Then Registro = Registro + MSqlStr("R4099") + ","
        If ChkR9000.Value = 1 Then Registro = Registro + MSqlStr("R9000") + ","
        Registro = Left(Registro, Len(Registro) - 1) + ")"
        '************************************************************************************************************************
        If Len(Registro) < 5 Then
            MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
            Exit Sub
        End If
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        LblTitLista = ""
        LblTitLista = LblTitLista + MCenterSt("PROTOCOLO ENVIO", 26) + " "
        LblTitLista = LblTitLista + "EE" + " "
        LblTitLista = LblTitLista + MCenterSt("CHAVE ACESSO", 36) + " "
        LblTitLista = LblTitLista + MCenterSt("PERÍODO", 17) + " "
        LblTitLista = LblTitLista + MCenterSt("TRANSMISSÃO", 14) + " "
        '************************************************************************************************************************
        FraLista.Visible = True: DoEvents
        '************************************************************************************************************************
        ListaLista.Clear
        '************************************************************************************************************************
        SQL = " SELECT Id," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " ChaveAcesso," + Chr(13)
        SQL = SQL + " DataInicio," + Chr(13)
        SQL = SQL + " DataTermino," + Chr(13)
        SQL = SQL + " TO_CHAR(DataHoraTransmissao,'DD/MM/RR-HH24:MI') AS Transmissao," + Chr(13)
        SQL = SQL + " ProtocoloEnvio," + Chr(13)
        SQL = SQL + " Xml" + Chr(13)
        SQL = SQL + " FROM Reinf" + Chr(13)
        SQL = SQL + " WHERE (TO_CHAR (DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR TO_CHAR(DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + ") " + Chr(13)
        SQL = SQL + " AND   CASE" + Chr(13)
        SQL = SQL + "            WHEN Registro = 'R1000' AND Situacao = '1' THEN 'Ok'" + Chr(13)
        SQL = SQL + "            WHEN Registro <> 'R1000' AND ProtocoloEnvio IS NOT NULL THEN 'Ok'" + Chr(13)
        SQL = SQL + "       END = 'Ok'" + Chr(13)
        SQL = SQL + " AND Xml IS NOT NULL" + Chr(13)
        SQL = SQL + " AND Registro IN " + Registro + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " ORDER BY Registro,Transmissao,ProtocoloEnvio"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TblCons("Registro") = "R1000" Then
                    Arq = PastaLinner + TblCons("Registro") + "_" + Replace(Replace(Replace(TblCons("Transmissao"), "/", ""), "-", ""), ":", "") + ".Xml"
                Else
                    Arq = PastaLinner + TblCons("Registro") + "_" + TblCons("ProtocoloEnvio") + ".Xml"
                End If
                Open Arq For Output As #1
                Print #1, TblCons("Xml")
                Close #1
                Ms = ""
                Ms = Ms + MLeftSt(TblCons("ProtocoloEnvio"), 26) + " "
                Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
                Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
                Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
                Ms = Ms + TblCons("Transmissao") + " "
                Ms = Ms + "SUCESSO" + " "
                Ms = MLeftSt(Ms, 300) + Arq
                ListaLista.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    If OptRetificado(2).Value = True Then
        If ChkR5011.Value = 0 Then
            '********************************************************************************************************************
            Registro = "("
            If ChkR1000.Value = 1 Then Registro = Registro + MSqlStr("R1000") + ","
            If ChkR2010.Value = 1 Then Registro = Registro + MSqlStr("R2010") + ","
            If ChkR2055.Value = 1 Then Registro = Registro + MSqlStr("R2055") + ","
            If ChkR2098.Value = 1 Then Registro = Registro + MSqlStr("R2098") + ","
            If ChkR2099.Value = 1 Then Registro = Registro + MSqlStr("R2099") + ","
            If ChkR4020.Value = 1 Then Registro = Registro + MSqlStr("R4020") + ","
            If ChkR4098.Value = 1 Then Registro = Registro + MSqlStr("R4098") + ","
            If ChkR4099.Value = 1 Then Registro = Registro + MSqlStr("R4099") + ","
            If ChkR9000.Value = 1 Then Registro = Registro + MSqlStr("R9000") + ","
            Registro = Left(Registro, Len(Registro) - 1) + ")"
            '********************************************************************************************************************
            If Len(Registro) < 5 Then
                MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
                Exit Sub
            End If
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            LblTitLista = ""
            LblTitLista = LblTitLista + MCenterSt("ID", 26) + " "
            LblTitLista = LblTitLista + "EE" + " "
            LblTitLista = LblTitLista + MCenterSt("CHAVE ACESSO", 36) + " "
            LblTitLista = LblTitLista + MCenterSt("PERÍODO", 17) + " "
            LblTitLista = LblTitLista + MCenterSt("TRANSMISSÃO", 14) + " "
            '********************************************************************************************************************
            FraLista.Visible = True: DoEvents
            '********************************************************************************************************************
            ListaLista.Clear
            '********************************************************************************************************************
            SQL = " SELECT Id," + Chr(13)
            SQL = SQL + "  Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " ChaveAcesso," + Chr(13)
            SQL = SQL + " DataInicio," + Chr(13)
            SQL = SQL + " DataTermino," + Chr(13)
            SQL = SQL + " TO_CHAR(DataHoraRecebimento,'DD/MM/RR-HH24:MI')AS Recebimento," + Chr(13)
            SQL = SQL + " ProtocoloRetorno," + Chr(13)
            SQL = SQL + "  XmlResultado" + Chr(13)
            SQL = SQL + "  FROM Reinf" + Chr(13)
            SQL = SQL + "  WHERE(TO_CHAR(DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + ")" + Chr(13)
            SQL = SQL + "  AND XmlResultado IS NOT NULL" + Chr(13)
            SQL = SQL + "  AND Registro IN " + Registro + Chr(13)
            SQL = SQL + "  ORDER BY Registro,DataHoraRecebimento"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Arq = PastaLinner + TblCons("Registro") + "_" + TblCons("Id") + ".Xml"
                    Open Arq For Output As #1
                    Print #1, TblCons("XmlResultado")
                    Close #1
                    Ms = ""
                    Ms = Ms + MLeftSt(TblCons("Id"), 26) + " "
                    Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
                    Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
                    Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
                    Ms = Ms + TblCons("Recebimento") + " "
                    Ms = MLeftSt(Ms, 300) + Arq
                    ListaLista.AddItem (Ms)
                    TblCons.MoveNext
                Wend
            End If
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
        Else
            '********************************************************************************************************************
            Registro = "('R5011')"
            '********************************************************************************************************************
            If Len(Registro) < 5 Then
                MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
                Exit Sub
            End If
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            LblTitLista = ""
            LblTitLista = LblTitLista + MCenterSt("ID", 26) + " "
            LblTitLista = LblTitLista + "EE" + " "
            LblTitLista = LblTitLista + MCenterSt("CHAVE ACESSO", 36) + " "
            LblTitLista = LblTitLista + MCenterSt("PERÍODO", 17) + " "
            LblTitLista = LblTitLista + MCenterSt("RETORNO", 14) + " "
            '********************************************************************************************************************
            FraLista.Visible = True: DoEvents
            '********************************************************************************************************************
            ListaLista.Clear
            '********************************************************************************************************************
            SQL = " SELECT F.Id," + Chr(13)
            SQL = SQL + " R.Registro," + Chr(13)
            SQL = SQL + " F.Empresa," + Chr(13)
            SQL = SQL + " F.ChaveAcesso," + Chr(13)
            SQL = SQL + " F.DataInicio," + Chr(13)
            SQL = SQL + " F.DataTermino," + Chr(13)
            SQL = SQL + " TO_CHAR(R.DataHoraRetorno,'DD/MM/RR-HH24:MI')AS Recebimento," + Chr(13)
            SQL = SQL + " F.ProtocoloRetorno," + Chr(13)
            SQL = SQL + " R.Xml_Retorno AS XmlResultado" + Chr(13)
            SQL = SQL + " FROM Reinf F,Reinf_Retorno R" + Chr(13)
            SQL = SQL + " WHERE F.Id = R.Id_Origem" + Chr(13)
            SQL = SQL + " AND (TO_CHAR(F.DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(F.DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(F.DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR  TO_CHAR(F.DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + ")" + Chr(13)
            SQL = SQL + " AND F.XmlResultado IS NOT NULL" + Chr(13)
            SQL = SQL + " AND R.Registro IN " + Registro + Chr(13)
            SQL = SQL + " ORDER BY R.Registro,F.DataHoraRecebimento"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Arq = PastaLinner + TblCons("Registro") + "_" + TblCons("Id") + ".Xml"
                    Open Arq For Output As #1
                    Print #1, TblCons("XmlResultado")
                    Close #1
                    Ms = ""
                    Ms = Ms + MLeftSt(TblCons("Id"), 26) + " "
                    Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
                    Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
                    Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
                    Ms = Ms + TblCons("Recebimento") + " "
                    Ms = MLeftSt(Ms, 300) + Arq
                    ListaLista.AddItem (Ms)
                    TblCons.MoveNext
                Wend
            End If
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    ListaLista.SetFocus
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub ListaLista_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If ListaLista.ListIndex < 0 Then
       ListaLista.ToolTipText = "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
    End If
End Sub
'********************************************************************************************************************************
Private Sub ListaLista_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
AA = AA
End Sub
Private Sub ListaLista_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
AA = AA
End Sub
'********************************************************************************************************************************
Private Sub ListaLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        ListaLista_DblClick
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        ListaLista.Clear
        FraLista.Visible = False
        ChkR1000.Value = 0
        ChkR2010.Value = 0
        ChkR2055.Value = 0
        ChkR2098.Value = 0
        ChkR2099.Value = 0
        ChkR4020.Value = 0
        ChkR4098.Value = 0
        ChkR4099.Value = 0
        ChkR5001.Value = 0
        ChkR5011.Value = 0
        ChkR9000.Value = 0
        OptRetificado(0).Value = True
        ListaLista.ToolTipText = "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
        Exit Sub
    End If
End Sub
Private Sub ListaLista_Click()
    If OptRetificado(1).Value = True Then
        TxtRecibo = Trim(Mid(ListaLista.List(ListaLista.ListIndex), 1, 27))
    End If
    ListaLista.ToolTipText = Trim(MLeft(ListaLista.List(ListaLista.ListIndex), "    "))
End Sub
Private Sub ListaLista_DblClick()
    '****************************************************************************************************************************
    Dim Arq As String
    Dim Tipo As String
    Dim Ret As String
    Dim RetBusca As String
    '****************************************************************************************************************************
    Arq = Mid(ListaLista.List(ListaLista.ListIndex), 301)
    '****************************************************************************************************************************
    Tipo = Mid(Arq, Len(PastaLinner) + 1, 5)
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
        Msg = MsgBox("Confirmar o Envio ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            CmdGerarValidar_Click
        End If
       Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       Open Arq For Input As #1
       Line Input #1, WW
       If MNull(WW) = "" Or UCase(MNull(WW)) = "NULL" Then
            Me.Hide
            MsgBox "Arquivo de Retorno Vazio ...", vbInformation, "Atenção !!! Retorno ..."
            Me.Show: DoEvents
            Close 1
            Exit Sub
       End If
       '************************************************************************************************************************
       If Tipo = "R1000" Or Tipo = "R2010" Or Tipo = "R2055" Or Tipo = "R2098" Or Tipo = "R2099" Or Tipo = "R5001" Or Tipo = "R5011" Or Tipo = "R9000" Then
          Pos = 1
          For A = 1 To 10
            If InStr(Pos, WW, "<descRetorno>") <> 0 Then
               Pos = InStr(Pos, WW, "<descRetorno>") + 1
            Else
               Exit For
            End If
          Next A
          Ret = ""
          RetBusca = MOcor_Entre(WW, "<descRetorno>", "</descRetorno>", Pos - 1)
          If RetBusca <> "" Then Ret = Ret + RetBusca
          RetBusca = MOcor_Entre(WW, "<dscResp>", "</dscResp>", Pos1)
          If RetBusca <> "" Then Ret = Ret + Chr(13) + Chr(13) + RetBusca
       End If
       '************************************************************************************************************************
       Close #1
       If Ret <> "" Then
            Me.Hide
            Msg = MsgBox(Ret + Chr(13) + Chr(13) + "Deseja visualizar o Xml ???", vbInformation + vbYesNo + vbDefaultButton2, "Atenção !!! Retorno ...")
            Me.Show: DoEvents
            If Msg = vbNo Then
               Exit Sub
            End If
       End If
    End If
    '****************************************************************************************************************************
    Open PastaLinner + "Xml.Bat" For Output As #1
    Print #1, "@Echo off"
    Print #1, "Cls"
    '****************************************************************************************************************************
    Print #1, Arq
    Print #1, "Exit"
    '****************************************************************************************************************************
    Close #1
   'RetVal = MShell(PastaLinner + "Xml.Bat", False)
    RetVal = Shell(PastaLinner + "Xml.Bat", vbMinimizedFocus)
    '****************************************************************************************************************************
End Sub
Private Sub CmdBrowser_Click()
    '****************************************************************************************************************************
    Registro = "("
    If ChkR1000.Value = 1 Then Registro = Registro + MSqlStr("R1000") + ","
    If ChkR2010.Value = 1 Then Registro = Registro + MSqlStr("R2010") + ","
    If ChkR2055.Value = 1 Then Registro = Registro + MSqlStr("R2055") + ","
    If ChkR2098.Value = 1 Then Registro = Registro + MSqlStr("R2098") + ","
    If ChkR2099.Value = 1 Then Registro = Registro + MSqlStr("R2099") + ","
    If ChkR4020.Value = 1 Then Registro = Registro + MSqlStr("R4020") + ","
    If ChkR4098.Value = 1 Then Registro = Registro + MSqlStr("R4098") + ","
    If ChkR4099.Value = 1 Then Registro = Registro + MSqlStr("R4099") + ","
    If ChkR9000.Value = 1 Then Registro = Registro + MSqlStr("R9000") + ","
    Registro = Left(Registro, Len(Registro) - 1) + ")"
    '****************************************************************************************************************************
    If Len(Registro) < 5 Then
       MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
       Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Empresa," + Chr(13)
    SQL = SQL + "  DataInicio,"
    SQL = SQL + "  DataTermino,"
    SQL = SQL + "  Registro,"
    SQL = SQL + "  TO_CHAR(DataHoraTransmissao,'DD/MM/RRRR HH24:MI:SS') AS DataHoraTransmissao," + Chr(13)
    SQL = SQL + "  Situacao," + Chr(13)
    SQL = SQL + "  CodigoResultado," + Chr(13)
    SQL = SQL + "  MensagemResultado," + Chr(13)
    SQL = SQL + "  MensagemResultado"
    SQL = SQL + "  FROM Reinf" + Chr(13)
    SQL = SQL + "  WHERE Registro IN " + Registro + Chr(13)
    SQL = SQL + "  AND   (TO_CHAR(DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + " )" + Chr(13)
    SQL = SQL + "  ORDER BY Empresa,Registro,DataHoraTransmissao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Arq = PastaLinner + "ReinfRet.Txt"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + TblCons("Empresa") + "  "
            Ms = Ms + TblCons("Registro") + "  "
            Ms = Ms + TblCons("DataHoraTransmissao") + "  "
            Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YYYY") + "  "
            Ms = Ms + Format(TblCons("DataTermino"), "DD/MM/YYYY") + "  "
            Ms = Ms + MLeftSt(TblCons("CodigoResultado"), 10) + "  "
            If TblCons("Situacao") = "1" Then
               Ms = Ms + "Enviado e Validado com Sucesso !!!"
            Else
               Ms = Ms + TblCons("MensagemResultado")
            End If
            Print #1, Ms
            '********************************************************************************************************************
            TblCons.MoveNext
            '********************************************************************************************************************
       Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function MLeftSp(Cpo As Variant) As Integer
    Dim LoopMLeftSp As Integer
    If IsNull(Cpo) Then
       MLeftSp = 0
    Else
        For LoopMLeftSp = 1 To Len(Cpo)
            If Mid(Cpo, LoopMLeftSp, 1) <> " " Then
               MLeftSp = LoopMLeftSp - 1
               Exit For
            End If
        Next LoopMLeftSp
    End If
End Function
'********************************************************************************************************************************
Public Function MXmlOpen(ByVal Arq As String)
    Dim FileNum As Integer
    FileNum = FreeFile
    Open Arq For Output As #FileNum
    XmlBuffer = FileNum
    XmlUltLinha = ""
End Function
'********************************************************************************************************************************
Public Function MXml(ByVal Tag As String, Optional ByVal Dado As String = "", Optional ByVal TagFechamento As String = "")
     Remark = (Trim(Tag))
     If Left(Remark, 1) = "'" Then Exit Function
     Dim FileNum As Integer
     FileNum = XmlBuffer
     If Dado = "" Then
        Print #FileNum, Tag
     Else
        Dado = Trim(MChrDos(Dado, True))
        Print #FileNum, Tag + Dado + TagFechamento
     End If
End Function
'********************************************************************************************************************************
Public Function MXmlClose()
    Close XmlBuffer
End Function
'********************************************************************************************************************************
Private Sub CmdSair_Click()
    Unload Me
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
