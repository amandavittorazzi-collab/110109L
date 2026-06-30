VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContFolhaEmpresa 
   Caption         =   "Vinculos de Avulsos/Tomadores/ProLabore"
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
   Icon            =   "FrmContFolhaEmpresa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   90
      TabIndex        =   47
      Top             =   420
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4215
         Left            =   120
         TabIndex        =   49
         Top             =   810
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   7435
         _Version        =   393216
         Tab             =   2
         TabHeight       =   520
         TabCaption(0)   =   "Avulsos"
         TabPicture(0)   =   "FrmContFolhaEmpresa.frx":08CA
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame2"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Tomadores"
         TabPicture(1)   =   "FrmContFolhaEmpresa.frx":08E6
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame3"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "ProLabore"
         TabPicture(2)   =   "FrmContFolhaEmpresa.frx":0902
         Tab(2).ControlEnabled=   -1  'True
         Tab(2).Control(0)=   "Frame4"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         Begin VB.Frame Frame4 
            Height          =   3500
            Left            =   180
            TabIndex        =   73
            Top             =   500
            Width           =   10635
            Begin VB.TextBox TxtProLabInssEmpCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   36
               Top             =   1425
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabInssEmpDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   34
               Top             =   1080
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabValorDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   42
               Top             =   2730
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabValorCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   44
               Top             =   3070
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabIrrfDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   38
               Top             =   1920
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabIrrfCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   40
               Top             =   2235
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabInssDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   30
               Top             =   270
               Width           =   1700
            End
            Begin VB.TextBox TxtProLabInssCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   32
               Top             =   620
               Width           =   1700
            End
            Begin VB.Label LblProLabInssEmpCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   37
               Top             =   1425
               Width           =   6120
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&Inss Empresa:"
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
               Left            =   180
               TabIndex        =   93
               Top             =   1080
               Width           =   1185
            End
            Begin VB.Label LblProLabInssEmpDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   35
               Top             =   1080
               Width           =   6120
            End
            Begin VB.Label Label3 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   92
               Top             =   1080
               Width           =   735
            End
            Begin VB.Label Label2 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   91
               Top             =   1425
               Width           =   735
            End
            Begin VB.Label Label47 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   82
               Top             =   3070
               Width           =   735
            End
            Begin VB.Label Label46 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   81
               Top             =   2730
               Width           =   735
            End
            Begin VB.Label LblProLabValorDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   43
               Top             =   2730
               Width           =   6120
            End
            Begin VB.Label Label44 
               AutoSize        =   -1  'True
               Caption         =   "&Valor :"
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
               Left            =   180
               TabIndex        =   80
               Top             =   2730
               Width           =   525
            End
            Begin VB.Label LblProLabValorCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   45
               Top             =   3070
               Width           =   6120
            End
            Begin VB.Label Label42 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   79
               Top             =   2235
               Width           =   735
            End
            Begin VB.Label Label41 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   78
               Top             =   1920
               Width           =   735
            End
            Begin VB.Label LblProLabIrrfDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   39
               Top             =   1920
               Width           =   6120
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               Caption         =   "&Irrf :"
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
               Left            =   180
               TabIndex        =   77
               Top             =   1920
               Width           =   345
            End
            Begin VB.Label LblProLabIrrfCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   41
               Top             =   2235
               Width           =   6120
            End
            Begin VB.Label Label37 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   76
               Top             =   620
               Width           =   735
            End
            Begin VB.Label Label36 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   75
               Top             =   270
               Width           =   735
            End
            Begin VB.Label LblProLabInssDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   31
               Top             =   270
               Width           =   6120
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&Inss :"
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
               Left            =   180
               TabIndex        =   74
               Top             =   270
               Width           =   450
            End
            Begin VB.Label LblProLabInssCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   33
               Top             =   620
               Width           =   6120
            End
         End
         Begin VB.Frame Frame3 
            Height          =   3500
            Left            =   -74820
            TabIndex        =   63
            Top             =   500
            Width           =   10635
            Begin VB.TextBox TxtTomadorValorDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   26
               Top             =   2730
               Width           =   1700
            End
            Begin VB.TextBox TxtTomadorValorCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   28
               Top             =   3070
               Width           =   1700
            End
            Begin VB.TextBox TxtTomadorIrrfDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   22
               Top             =   1080
               Width           =   1700
            End
            Begin VB.TextBox TxtTomadorIrrfCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   24
               Top             =   1400
               Width           =   1700
            End
            Begin VB.TextBox TxtTomadorInssDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   18
               Top             =   270
               Width           =   1700
            End
            Begin VB.TextBox TxtTomadorInssCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   20
               Top             =   620
               Width           =   1700
            End
            Begin VB.Label Label35 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   72
               Top             =   3070
               Width           =   735
            End
            Begin VB.Label Label34 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   71
               Top             =   2730
               Width           =   735
            End
            Begin VB.Label LblTomadorValorDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   27
               Top             =   2730
               Width           =   6120
            End
            Begin VB.Label Label32 
               AutoSize        =   -1  'True
               Caption         =   "&Valor :"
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
               Left            =   180
               TabIndex        =   70
               Top             =   2730
               Width           =   525
            End
            Begin VB.Label LblTomadorValorCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   29
               Top             =   3070
               Width           =   6120
            End
            Begin VB.Label Label30 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   69
               Top             =   1400
               Width           =   735
            End
            Begin VB.Label Label29 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   68
               Top             =   1080
               Width           =   735
            End
            Begin VB.Label LblTomadorIrrfDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   23
               Top             =   1080
               Width           =   6120
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "&Irrf :"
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
               Left            =   180
               TabIndex        =   67
               Top             =   1080
               Width           =   345
            End
            Begin VB.Label LblTomadorIrrfCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   25
               Top             =   1400
               Width           =   6120
            End
            Begin VB.Label Label25 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   66
               Top             =   620
               Width           =   735
            End
            Begin VB.Label Label24 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   65
               Top             =   270
               Width           =   735
            End
            Begin VB.Label LblTomadorInssDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   19
               Top             =   270
               Width           =   6120
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "&Inss :"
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
               Left            =   180
               TabIndex        =   64
               Top             =   270
               Width           =   450
            End
            Begin VB.Label LblTomadorInssCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   21
               Top             =   620
               Width           =   6120
            End
         End
         Begin VB.Frame Frame2 
            Height          =   3500
            Left            =   -74820
            TabIndex        =   50
            Top             =   500
            Width           =   10635
            Begin VB.TextBox TxtAvulsoValorDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   14
               Top             =   2730
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoValorCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   16
               Top             =   3070
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoSestDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   10
               Top             =   1890
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoSestCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   12
               Top             =   2220
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoIrrfDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   6
               Top             =   1080
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoIrrfCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   8
               Top             =   1400
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoInssDb 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   2
               Top             =   270
               Width           =   1700
            End
            Begin VB.TextBox TxtAvulsoInssCr 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2475
               MaxLength       =   13
               TabIndex        =   4
               Top             =   620
               Width           =   1700
            End
            Begin VB.Label Label20 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   62
               Top             =   3070
               Width           =   735
            End
            Begin VB.Label Label19 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   61
               Top             =   2730
               Width           =   735
            End
            Begin VB.Label LblAvulsoValorDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   15
               Top             =   2730
               Width           =   6120
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Empresa :"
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
               Left            =   180
               TabIndex        =   60
               Top             =   2730
               Width           =   1305
            End
            Begin VB.Label LblAvulsoValorCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   17
               Top             =   3070
               Width           =   6120
            End
            Begin VB.Label Label15 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   59
               Top             =   2280
               Width           =   735
            End
            Begin VB.Label Label14 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   58
               Top             =   1920
               Width           =   735
            End
            Begin VB.Label LblAvulsoSestDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   11
               Top             =   1890
               Width           =   6120
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "&Sest/Senat :"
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
               Left            =   180
               TabIndex        =   57
               Top             =   1950
               Width           =   975
            End
            Begin VB.Label LblAvulsoSestCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   13
               Top             =   2220
               Width           =   6120
            End
            Begin VB.Label Label10 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   56
               Top             =   1400
               Width           =   735
            End
            Begin VB.Label Label9 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   55
               Top             =   1080
               Width           =   735
            End
            Begin VB.Label LblAvulsoIrrfDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   7
               Top             =   1080
               Width           =   6120
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Irrf :"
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
               Left            =   180
               TabIndex        =   54
               Top             =   1080
               Width           =   345
            End
            Begin VB.Label LblAvulsoIrrfCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   9
               Top             =   1400
               Width           =   6120
            End
            Begin VB.Label Label5 
               Caption         =   "&Credite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   53
               Top             =   620
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "&Debite :"
               Height          =   225
               Left            =   1680
               TabIndex        =   52
               Top             =   270
               Width           =   735
            End
            Begin VB.Label LblAvulsoInssDbDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   3
               Top             =   270
               Width           =   6120
            End
            Begin VB.Label LblDebiteCorr 
               AutoSize        =   -1  'True
               Caption         =   "&Inss :"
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
               Left            =   180
               TabIndex        =   51
               Top             =   270
               Width           =   450
            End
            Begin VB.Label LblAvulsoInssCrDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4185
               TabIndex        =   5
               Top             =   620
               Width           =   6120
            End
         End
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   0
         Top             =   400
         Width           =   420
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   46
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
         TabIndex        =   83
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContFolhaEmpresa.frx":091E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   84
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContFolhaEmpresa.frx":1070
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   85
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
         TabIndex        =   86
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContFolhaEmpresa.frx":17C2
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   87
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContFolhaEmpresa.frx":1F14
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   88
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContFolhaEmpresa.frx":2666
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   89
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5490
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
               Picture         =   "FrmContFolhaEmpresa.frx":2C00
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":2F1C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":3238
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":3554
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":3E30
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":414C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":45A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":49F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContFolhaEmpresa.frx":4D10
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   315
         Left            =   250
         TabIndex        =   48
         Top             =   400
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1890
         TabIndex        =   1
         Top             =   400
         Width           =   6330
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   90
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
Attribute VB_Name = "FrmContFolhaEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContFolhaEmpresa As Recordset
Dim TblContFolhaEmpresaAux As Recordset
Dim Empresa As String

Private Sub Form_Load()
    ServerOk = "OK"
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
    OptEmpresa.Visible = False
    OptEmpresa.Visible = False
    OptEmpresa.Value = False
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
    TxtEmpresa.Enabled = True
    TxtAvulsoInssDb.Enabled = True
    TxtAvulsoInssCr.Enabled = True
    TxtAvulsoIrrfDb.Enabled = True
    TxtAvulsoIrrfCr.Enabled = True
    TxtAvulsoSestDb.Enabled = True
    TxtAvulsoSestCr.Enabled = True
    TxtAvulsoValorDb.Enabled = True
    TxtAvulsoValorCr.Enabled = True
    TxtTomadorInssDb.Enabled = True
    TxtTomadorInssCr.Enabled = True
    TxtTomadorIrrfDb.Enabled = True
    TxtTomadorIrrfCr.Enabled = True
    TxtTomadorValorDb.Enabled = True
    TxtTomadorValorCr.Enabled = True
    TxtProLabInssDb.Enabled = True
    TxtProLabInssCr.Enabled = True
    TxtProLabInssEmpDb.Enabled = True
    TxtProLabInssEmpCr.Enabled = True
    TxtProLabIrrfDb.Enabled = True
    TxtProLabIrrfCr.Enabled = True
    TxtProLabValorDb.Enabled = True
    TxtProLabValorCr.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtAvulsoInssDb.Enabled = False
    TxtAvulsoInssCr.Enabled = False
    TxtAvulsoIrrfDb.Enabled = False
    TxtAvulsoIrrfCr.Enabled = False
    TxtAvulsoSestDb.Enabled = False
    TxtAvulsoSestCr.Enabled = False
    TxtAvulsoValorDb.Enabled = False
    TxtAvulsoValorCr.Enabled = False
    TxtTomadorInssDb.Enabled = False
    TxtTomadorInssCr.Enabled = False
    TxtTomadorIrrfDb.Enabled = False
    TxtTomadorIrrfCr.Enabled = False
    TxtTomadorValorDb.Enabled = False
    TxtTomadorValorCr.Enabled = False
    TxtProLabInssDb.Enabled = False
    TxtProLabInssCr.Enabled = False
    TxtProLabInssEmpDb.Enabled = False
    TxtProLabInssEmpCr.Enabled = False
    TxtProLabIrrfDb.Enabled = False
    TxtProLabIrrfCr.Enabled = False
    TxtProLabValorDb.Enabled = False
    TxtProLabValorCr.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM ContFolhaEmpresa WHERE Empresa = " + AspTip + TblContFolhaEmpresa("Empresa") + AspTip
    Set TblContFolhaEmpresaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContFolhaEmpresaAux("Empresa"))) Then TxtEmpresa = Trim(TblContFolhaEmpresaAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoInssDb"))) Then TxtAvulsoInssDb = Trim(TblContFolhaEmpresaAux("AvulsoInssDb")) Else TxtAvulsoInssDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoInssCr"))) Then TxtAvulsoInssCr = Trim(TblContFolhaEmpresaAux("AvulsoInssCr")) Else TxtAvulsoInssCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoIrrfDb"))) Then TxtAvulsoIrrfDb = Trim(TblContFolhaEmpresaAux("AvulsoIrrfDb")) Else TxtAvulsoIrrfDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoIrrfCr"))) Then TxtAvulsoIrrfCr = Trim(TblContFolhaEmpresaAux("AvulsoIrrfCr")) Else TxtAvulsoIrrfCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoSestDb"))) Then TxtAvulsoSestDb = Trim(TblContFolhaEmpresaAux("AvulsoSestDb")) Else TxtAvulsoSestDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoSestCr"))) Then TxtAvulsoSestCr = Trim(TblContFolhaEmpresaAux("AvulsoSestCr")) Else TxtAvulsoSestCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoValorDb"))) Then TxtAvulsoValorDb = Trim(TblContFolhaEmpresaAux("AvulsoValorDb")) Else TxtAvulsoValorDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("AvulsoValorCr"))) Then TxtAvulsoValorCr = Trim(TblContFolhaEmpresaAux("AvulsoValorCr")) Else TxtAvulsoValorCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorInssDb"))) Then TxtTomadorInssDb = Trim(TblContFolhaEmpresaAux("TomadorInssDb")) Else TxtTomadorInssDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorInssCr"))) Then TxtTomadorInssCr = Trim(TblContFolhaEmpresaAux("TomadorInssCr")) Else TxtTomadorInssCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorIrrfDb"))) Then TxtTomadorIrrfDb = Trim(TblContFolhaEmpresaAux("TomadorIrrfDb")) Else TxtTomadorIrrfDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorIrrfCr"))) Then TxtTomadorIrrfCr = Trim(TblContFolhaEmpresaAux("TomadorIrrfCr")) Else TxtTomadorIrrfCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorValorDb"))) Then TxtTomadorValorDb = Trim(TblContFolhaEmpresaAux("TomadorValorDb")) Else TxtTomadorValorDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("TomadorValorCr"))) Then TxtTomadorValorCr = Trim(TblContFolhaEmpresaAux("TomadorValorCr")) Else TxtTomadorValorCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabInssDb"))) Then TxtProLabInssDb = Trim(TblContFolhaEmpresaAux("ProLabInssDb")) Else TxtProLabInssDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabInssCr"))) Then TxtProLabInssCr = Trim(TblContFolhaEmpresaAux("ProLabInssCr")) Else TxtProLabInssCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabInssEmpDb"))) Then TxtProLabInssEmpDb = Trim(TblContFolhaEmpresaAux("ProLabInssEmpDb")) Else TxtProLabInssEmpDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabInssEmpCr"))) Then TxtProLabInssEmpCr = Trim(TblContFolhaEmpresaAux("ProLabInssEmpCr")) Else TxtProLabInssEmpCr = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabIrrfDb"))) Then TxtProLabIrrfDb = Trim(TblContFolhaEmpresaAux("ProLabIrrfDb")) Else TxtProLabIrrfDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabIrrfCr"))) Then TxtProLabIrrfCr = Trim(TblContFolhaEmpresaAux("ProLabIrrfCr")) Else TxtProLabIrrfDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabValorDb"))) Then TxtProLabValorDb = Trim(TblContFolhaEmpresaAux("ProLabValorDb")) Else TxtProLabValorDb = ""
    If Not (IsNull(TblContFolhaEmpresaAux("ProLabValorCr"))) Then TxtProLabValorCr = Trim(TblContFolhaEmpresaAux("ProLabValorCr")) Else TxtProLabValorCr = ""
    DescricaoEmpresa
    DescricaoAvulsoInssDb
    DescricaoAvulsoInssCr
    DescricaoAvulsoIrrfDb
    DescricaoAvulsoIrrfCr
    DescricaoAvulsoSestDb
    DescricaoAvulsoSestCr
    DescricaoAvulsoValorDb
    DescricaoAvulsoValorCr
    DescricaoTomadorInssDb
    DescricaoTomadorInssCr
    DescricaoTomadorIrrfDb
    DescricaoTomadorIrrfCr
    DescricaoTomadorValorDb
    DescricaoTomadorValorCr
    DescricaoProLabInssDb
    DescricaoProLabInssCr
    DescricaoProLabInssEmpCr
    DescricaoProLabInssEmpDb
    DescricaoProLabIrrfDb
    DescricaoProLabIrrfCr
    DescricaoProLabValorDb
    DescricaoProLabValorCr
    Empresa = TxtEmpresa
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoInssDb": CpoTxt(NCpo) = TxtAvulsoInssDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoInssCr": CpoTxt(NCpo) = TxtAvulsoInssCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoIrrfDb": CpoTxt(NCpo) = TxtAvulsoIrrfDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoIrrfCr": CpoTxt(NCpo) = TxtAvulsoIrrfCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoSestDb": CpoTxt(NCpo) = TxtAvulsoSestDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoSestCr": CpoTxt(NCpo) = TxtAvulsoSestCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoValorDb": CpoTxt(NCpo) = TxtAvulsoValorDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "AvulsoValorCr": CpoTxt(NCpo) = TxtAvulsoValorCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorInssDb": CpoTxt(NCpo) = TxtTomadorInssDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorInssCr": CpoTxt(NCpo) = TxtTomadorInssCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorIrrfDb": CpoTxt(NCpo) = TxtTomadorIrrfDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorIrrfCr": CpoTxt(NCpo) = TxtTomadorIrrfCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorValorDb": CpoTxt(NCpo) = TxtTomadorValorDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "TomadorValorCr": CpoTxt(NCpo) = TxtTomadorValorCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabInssDb": CpoTxt(NCpo) = TxtProLabInssDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabInssCr": CpoTxt(NCpo) = TxtProLabInssCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabIrrfDb": CpoTxt(NCpo) = TxtProLabIrrfDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabIrrfCr": CpoTxt(NCpo) = TxtProLabIrrfCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabValorDb": CpoTxt(NCpo) = TxtProLabValorDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabValorCr": CpoTxt(NCpo) = TxtProLabValorCr: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabInssEmpDb": CpoTxt(NCpo) = TxtProLabInssEmpDb: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "ProLabInssEmpCr": CpoTxt(NCpo) = TxtProLabInssEmpCr: CpoMas(NCpo) = "A13"
    
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContFolhaEmpresa WHERE Empresa=" + MSqlStr(TxtEmpresa)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = "SELECT Max(Empresa) FROM ContFolhaEmpresa"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxEmpresa = 0
        If Not (TblCons.EOF) Then MaxEmpresa = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContFolhaEmpresa WHERE Empresa = " + MSqlStr(TxtEmpresa)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtEmpresa) < Val(MaxEmpresa) Then TxtEmpresa = MaxEmpresa
            TxtEmpresa = CStr(Val(TxtEmpresa) + 1)
            MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
            CpoTxt(1) = TxtEmpresa
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContFolhaEmpresa(" + Chr(13)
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContFolhaEmpresa SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Empresa=" + AspTip + Empresa + AspTip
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
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    TxtAvulsoInssDb = ""
    LblAvulsoInssDbDescricao.Caption = ""
    TxtAvulsoInssCr = ""
    LblAvulsoInssCrDescricao.Caption = ""
    TxtAvulsoIrrfDb = ""
    LblAvulsoIrrfDbDescricao.Caption = ""
    TxtAvulsoIrrfCr = ""
    LblAvulsoIrrfCrDescricao.Caption = ""
    TxtAvulsoSestDb = ""
    LblAvulsoSestDbDescricao.Caption = ""
    TxtAvulsoSestCr = ""
    LblAvulsoSestCrDescricao.Caption = ""
    TxtAvulsoValorDb = ""
    LblAvulsoValorDbDescricao.Caption = ""
    TxtAvulsoValorCr = ""
    LblAvulsoValorCrDescricao.Caption = ""
    TxtTomadorInssDb = ""
    LblTomadorInssDbDescricao.Caption = ""
    TxtTomadorInssCr = ""
    LblTomadorInssCrDescricao.Caption = ""
    TxtTomadorIrrfDb = ""
    LblTomadorIrrfDbDescricao.Caption = ""
    TxtTomadorIrrfCr = ""
    LblTomadorIrrfCrDescricao.Caption = ""
    TxtTomadorValorDb = ""
    LblTomadorValorDbDescricao.Caption = ""
    TxtTomadorValorCr = ""
    LblTomadorValorCrDescricao.Caption = ""
    TxtProLabInssDb = ""
    LblProLabInssDbDescricao.Caption = ""
    TxtProLabInssCr = ""
    LblProLabInssCrDescricao.Caption = ""
    TxtProLabInssEmpDb = ""
    LblProLabInssEmpDbDescricao = ""
    TxtProLabInssEmpCr = ""
    LblProLabInssEmpCrDescricao = ""
    TxtProLabIrrfDb = ""
    LblProLabIrrfDbDescricao.Caption = ""
    TxtProLabIrrfCr = ""
    LblProLabIrrfCrDescricao.Caption = ""
    TxtProLabValorDb = ""
    LblProLabValorDbDescricao.Caption = ""
    TxtProLabValorCr = ""
    LblProLabValorCrDescricao.Caption = ""
    TxtProLabInssEmpDb = ""
    LblProLabInssEmpDbDescricao = ""
    FocoPoint = False
    TabNavegacao.Tab = 0
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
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
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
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
        OptEmpresa.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpresa.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContFolhaEmpresa.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContFolhaEmpresa"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContFolhaEmpresa.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Empresa <> TxtEmpresa Then
            SQL = "SELECT Empresa FROM ContFolhaEmpresa WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblContFolhaEmpresa = AbreTabela.SqlSELECT(SQL)
            If Not (TblContFolhaEmpresa.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtEmpresa.SetFocus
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
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
10
    Gravar.Enabled = False
    TxtEmpresa.SetFocus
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
    TblContFolhaEmpresa.MoveFirst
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
    If TblContFolhaEmpresa.BOF Then Exit Sub
    TblContFolhaEmpresa.MovePrevious
    If TblContFolhaEmpresa.BOF Then Exit Sub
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
    If TblContFolhaEmpresa.EOF Then Exit Sub
    TblContFolhaEmpresa.MoveNext
    If TblContFolhaEmpresa.EOF Then Exit Sub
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

Private Sub TxtProLabInssEmpCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabInssEmpCr.SelStart = 0
    TxtProLabInssEmpCr.SelLength = Len(TxtProLabInssEmpCr)
    TxtProLabInssEmpCr.BackColor = &H80000016
End Sub


Private Sub TxtProLabInssEmpCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabInssEmpCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabInssEmpCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub


Private Sub TxtProLabInssEmpCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub

Private Sub TxtProLabInssEmpCr_LostFocus()
    TxtProLabInssEmpCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabInssEmpCr) <> 0 Then
        DescricaoProLabInssEmpCr
    End If
End Sub

Private Sub TxtProLabInssEmpDb_GotFocus()
    TabNavegacao.Tab = 2
    MensStatusBar "[F1]-Grid"
    TxtProLabInssEmpDb.SelStart = 0
    TxtProLabInssEmpDb.SelLength = Len(TxtProLabInssEmpDb)
    TxtProLabInssEmpDb.BackColor = &H80000016
End Sub


Private Sub TxtProLabInssEmpDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabInssEmpDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabInssEmpDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub


Private Sub TxtProLabInssEmpDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub

Private Sub TxtProLabInssEmpDb_LostFocus()
    TxtProLabInssEmpDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabInssEmpDb) <> 0 Then
        DescricaoProLabInssEmpDb
    End If
End Sub

Private Sub Ultimo_Click()
    On Error Resume Next
    TblContFolhaEmpresa.MoveLast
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
    Navega.SelStart = TblContFolhaEmpresa.AbsolutePosition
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
    TblContFolhaEmpresa.MoveFirst
    TblContFolhaEmpresa.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContFolhaEmpresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContFolhaEmpresa ORDER BY Empresa"
    Set TblContFolhaEmpresa = AbreTabela.SqlSELECT(SQL)
    TblContFolhaEmpresa.MoveFirst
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
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "" Then Exit Sub
    TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid   [F5]-Folha"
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
    If KeyCode = vbKeyF5 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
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
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 0: TxtAvulsoInssDb.SetFocus: Exit Sub
    If KeyAscii = Asc("P") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If

    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtEmpresa = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtEmpresa = "" Then Exit Sub
    If Left(TxtEmpresa, 1) <> "P" Then MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Empresa não Cadastrada", vbInformation, "Atenção"
        Limpa_Campos
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    LblEmpresaDescricao = TblCons("Nome")
    Set TblCons = Nothing
    SQL = "SELECT Empresa FROM ContFolhaEmpresa WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContFolhaEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblContFolhaEmpresa.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtEmpresa.SetFocus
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
            TxtEmpresa.SetFocus
            Exit Sub
        End If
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
            MsgBox "Empresa Não Cadastrada", vbExclamation, "Atenção"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoInssDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoInssDb.SelStart = 0
    TxtAvulsoInssDb.SelLength = Len(TxtAvulsoInssDb)
    TxtAvulsoInssDb.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoInssDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoInssDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoInssDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoInssDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoInssDb_LostFocus()
    TxtAvulsoInssDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoInssDb) <> 0 Then
        DescricaoAvulsoInssDb
    End If
End Sub
Private Sub DescricaoAvulsoInssDb()
    If TxtAvulsoInssDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoInssDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoInssDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoInssDbDescricao.Caption = ""
        If TxtAvulsoInssDb <> "" Then
            MsgBox "Débito Avulso Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoInssDb = ""
            TxtAvulsoInssDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoInssCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoInssCr.SelStart = 0
    TxtAvulsoInssCr.SelLength = Len(TxtAvulsoInssCr)
    TxtAvulsoInssCr.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoInssCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoInssCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoInssCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoInssCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoInssCr_LostFocus()
    TxtAvulsoInssCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoInssCr) <> 0 Then
        DescricaoAvulsoInssCr
    End If
End Sub
Private Sub DescricaoAvulsoInssCr()
    If TxtAvulsoInssCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoInssCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoInssCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoInssCrDescricao.Caption = ""
        If TxtAvulsoInssCr <> "" Then
            MsgBox "Crédito Avulso Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoInssCr = ""
            TxtAvulsoInssCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoIrrfDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoIrrfDb.SelStart = 0
    TxtAvulsoIrrfDb.SelLength = Len(TxtAvulsoIrrfDb)
    TxtAvulsoIrrfDb.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoIrrfDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoIrrfDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoIrrfDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoIrrfDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoIrrfDb_LostFocus()
    TxtAvulsoIrrfDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoIrrfDb) <> 0 Then
        DescricaoAvulsoIrrfDb
    End If
End Sub
Private Sub DescricaoAvulsoIrrfDb()
    If TxtAvulsoIrrfDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoIrrfDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoIrrfDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoIrrfDbDescricao.Caption = ""
        If TxtAvulsoIrrfDb <> "" Then
            MsgBox "Débito Avulso Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoIrrfDb = ""
            TxtAvulsoIrrfDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoIrrfCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoIrrfCr.SelStart = 0
    TxtAvulsoIrrfCr.SelLength = Len(TxtAvulsoIrrfCr)
    TxtAvulsoIrrfCr.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoIrrfCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoIrrfCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoIrrfCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoIrrfCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoIrrfCr_LostFocus()
    TxtAvulsoIrrfCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoIrrfCr) <> 0 Then
        DescricaoAvulsoIrrfCr
    End If
End Sub
Private Sub DescricaoAvulsoIrrfCr()
    If TxtAvulsoIrrfCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoIrrfCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoIrrfCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoIrrfCrDescricao.Caption = ""
        If TxtAvulsoIrrfCr <> "" Then
            MsgBox " Crédito Avulso Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoIrrfCr = ""
            TxtAvulsoIrrfCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoSestDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoSestDb.SelStart = 0
    TxtAvulsoSestDb.SelLength = Len(TxtAvulsoSestDb)
    TxtAvulsoSestDb.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoSestDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoSestDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoSestDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoSestDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoSestDb_LostFocus()
    TxtAvulsoSestDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoSestDb) <> 0 Then
        DescricaoAvulsoSestDb
    End If
End Sub
Private Sub DescricaoAvulsoSestDb()
    If TxtAvulsoSestDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoSestDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoSestDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoSestDbDescricao.Caption = ""
        If TxtAvulsoSestDb <> "" Then
            MsgBox "Débito AvulsoSest Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoSestDb = ""
            TxtAvulsoSestDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoSestCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoSestCr.SelStart = 0
    TxtAvulsoSestCr.SelLength = Len(TxtAvulsoSestCr)
    TxtAvulsoSestCr.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoSestCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoSestCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoSestCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoSestCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoSestCr_LostFocus()
    TxtAvulsoSestCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoSestCr) <> 0 Then
        DescricaoAvulsoSestCr
    End If
End Sub
Private Sub DescricaoAvulsoSestCr()
    If TxtAvulsoSestCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoSestCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoSestCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoSestCrDescricao.Caption = ""
        If TxtAvulsoSestCr <> "" Then
            MsgBox "Crédito AvulsoSest Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoSestCr = ""
            TxtAvulsoSestCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoValorDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAvulsoValorDb.SelStart = 0
    TxtAvulsoValorDb.SelLength = Len(TxtAvulsoValorDb)
    TxtAvulsoValorDb.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoValorDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoValorDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoValorDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoValorDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoValorDb_LostFocus()
    TxtAvulsoValorDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoValorDb) <> 0 Then
        DescricaoAvulsoValorDb
    End If
End Sub
Private Sub DescricaoAvulsoValorDb()
    If TxtAvulsoValorDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoValorDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoValorDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoValorDbDescricao.Caption = ""
        If TxtAvulsoValorDb <> "" Then
            MsgBox "Débito Avulso Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoValorDb = ""
            TxtAvulsoValorDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAvulsoValorCr_GotFocus()
    TabNavegacao.Tab = 0
    MensStatusBar "[F1]-Grid"
    TxtAvulsoValorCr.SelStart = 0
    TxtAvulsoValorCr.SelLength = Len(TxtAvulsoValorCr)
    TxtAvulsoValorCr.BackColor = &H80000016
End Sub
Private Sub TxtAvulsoValorCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAvulsoValorCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtAvulsoValorCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAvulsoValorCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAvulsoValorCr_LostFocus()
    TxtAvulsoValorCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAvulsoValorCr) <> 0 Then
        DescricaoAvulsoValorCr
    End If
End Sub
Private Sub DescricaoAvulsoValorCr()
    If TxtAvulsoValorCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtAvulsoValorCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAvulsoValorCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblAvulsoValorCrDescricao.Caption = ""
        If TxtAvulsoValorCr <> "" Then
            MsgBox "Crédito Avulso Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtAvulsoValorCr = ""
            TxtAvulsoValorCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorInssDb_GotFocus()
    TabNavegacao.Tab = 1
    MensStatusBar "[F1]-Grid"
    TxtTomadorInssDb.SelStart = 0
    TxtTomadorInssDb.SelLength = Len(TxtTomadorInssDb)
    TxtTomadorInssDb.BackColor = &H80000016
End Sub
Private Sub TxtTomadorInssDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorInssDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorInssDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorInssDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorInssDb_LostFocus()
    TxtTomadorInssDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorInssDb) <> 0 Then
        DescricaoTomadorInssDb
    End If
End Sub
Private Sub DescricaoTomadorInssDb()
    If TxtTomadorInssDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorInssDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorInssDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorInssDbDescricao.Caption = ""
        If TxtTomadorInssDb <> "" Then
            MsgBox "Débito Tomador Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorInssDb = ""
            TxtTomadorInssDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorInssCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTomadorInssCr.SelStart = 0
    TxtTomadorInssCr.SelLength = Len(TxtTomadorInssCr)
    TxtTomadorInssCr.BackColor = &H80000016
End Sub
Private Sub TxtTomadorInssCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorInssCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorInssCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorInssCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorInssCr_LostFocus()
    TxtTomadorInssCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorInssCr) <> 0 Then
        DescricaoTomadorInssCr
    End If
End Sub
Private Sub DescricaoTomadorInssCr()
    If TxtTomadorInssCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorInssCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorInssCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorInssCrDescricao.Caption = ""
        If TxtTomadorInssCr <> "" Then
            MsgBox "Crédito Tomador Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorInssCr = ""
            TxtTomadorInssCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorIrrfDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTomadorIrrfDb.SelStart = 0
    TxtTomadorIrrfDb.SelLength = Len(TxtTomadorIrrfDb)
    TxtTomadorIrrfDb.BackColor = &H80000016
End Sub
Private Sub TxtTomadorIrrfDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorIrrfDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorIrrfDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorIrrfDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorIrrfDb_LostFocus()
    TxtTomadorIrrfDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorIrrfDb) <> 0 Then
        DescricaoTomadorIrrfDb
    End If
End Sub
Private Sub DescricaoTomadorIrrfDb()
    If TxtTomadorIrrfDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorIrrfDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorIrrfDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorIrrfDbDescricao.Caption = ""
        If TxtTomadorIrrfDb <> "" Then
            MsgBox "Débito Tomador Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorIrrfDb = ""
            TxtTomadorIrrfDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorIrrfCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTomadorIrrfCr.SelStart = 0
    TxtTomadorIrrfCr.SelLength = Len(TxtTomadorIrrfCr)
    TxtTomadorIrrfCr.BackColor = &H80000016
End Sub
Private Sub TxtTomadorIrrfCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorIrrfCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorIrrfCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorIrrfCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorIrrfCr_LostFocus()
    TxtTomadorIrrfCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorIrrfCr) <> 0 Then
        DescricaoTomadorIrrfCr
    End If
End Sub
Private Sub DescricaoTomadorIrrfCr()
    If TxtTomadorIrrfCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorIrrfCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorIrrfCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorIrrfCrDescricao.Caption = ""
        If TxtTomadorIrrfCr <> "" Then
            MsgBox "Crédito Tomador Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorIrrfCr = ""
            TxtTomadorIrrfCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorValorDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTomadorValorDb.SelStart = 0
    TxtTomadorValorDb.SelLength = Len(TxtTomadorValorDb)
    TxtTomadorValorDb.BackColor = &H80000016
End Sub
Private Sub TxtTomadorValorDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorValorDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorValorDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorValorDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorValorDb_LostFocus()
    TxtTomadorValorDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorValorDb) <> 0 Then
        DescricaoTomadorValorDb
    End If
End Sub
Private Sub DescricaoTomadorValorDb()
    If TxtTomadorValorDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorValorDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorValorDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorValorDbDescricao.Caption = ""
        If TxtTomadorValorDb <> "" Then
            MsgBox "Débito Tomador Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorValorDb = ""
            TxtTomadorValorDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTomadorValorCr_GotFocus()
    TabNavegacao.Tab = 1
    MensStatusBar "[F1]-Grid"
    TxtTomadorValorCr.SelStart = 0
    TxtTomadorValorCr.SelLength = Len(TxtTomadorValorCr)
    TxtTomadorValorCr.BackColor = &H80000016
End Sub
Private Sub TxtTomadorValorCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTomadorValorCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtTomadorValorCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTomadorValorCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTomadorValorCr_LostFocus()
    TxtTomadorValorCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTomadorValorCr) <> 0 Then
        DescricaoTomadorValorCr
    End If
End Sub
Private Sub DescricaoTomadorValorCr()
    If TxtTomadorValorCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtTomadorValorCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTomadorValorCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblTomadorValorCrDescricao.Caption = ""
        If TxtTomadorValorCr <> "" Then
            MsgBox "Crédito Tomador Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtTomadorValorCr = ""
            TxtTomadorValorCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtProLabInssDb_GotFocus()
    TabNavegacao.Tab = 2
    MensStatusBar "[F1]-Grid"
    TxtProLabInssDb.SelStart = 0
    TxtProLabInssDb.SelLength = Len(TxtProLabInssDb)
    TxtProLabInssDb.BackColor = &H80000016
End Sub
Private Sub TxtProLabInssDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabInssDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabInssDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabInssDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabInssDb_LostFocus()
    TxtProLabInssDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabInssDb) <> 0 Then
        DescricaoProLabInssDb
    End If
End Sub
Private Sub DescricaoProLabInssDb()
    If TxtProLabInssDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabInssDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabInssDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabInssDbDescricao.Caption = ""
        If TxtProLabInssDb <> "" Then
            MsgBox "Débito Pro Labore Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabInssDb = ""
            TxtProLabInssDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub TxtProLabInssCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabInssCr.SelStart = 0
    TxtProLabInssCr.SelLength = Len(TxtProLabInssCr)
    TxtProLabInssCr.BackColor = &H80000016
End Sub
Private Sub TxtProLabInssCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabInssCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabInssCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabInssCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabInssCr_LostFocus()
    TxtProLabInssCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabInssCr) <> 0 Then
        DescricaoProLabInssCr
    End If
End Sub
Private Sub DescricaoProLabInssCr()
    If TxtProLabInssCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabInssCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabInssCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabInssCrDescricao.Caption = ""
        If TxtProLabInssCr <> "" Then
            MsgBox "Crédito Pro Labore Inss Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabInssCr = ""
            TxtProLabInssCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub DescricaoProLabInssEmpCr()
    If TxtProLabInssEmpCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabInssEmpCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabInssEmpCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabInssEmpCrDescricao.Caption = ""
        If TxtProLabInssEmpCr <> "" Then
            MsgBox "Crédito Pro Labore Inss Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabInssEmpCr = ""
            TxtProLabInssEmpCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtProLabIrrfDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabIrrfDb.SelStart = 0
    TxtProLabIrrfDb.SelLength = Len(TxtProLabIrrfDb)
    TxtProLabIrrfDb.BackColor = &H80000016
End Sub
Private Sub TxtProLabIrrfDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabIrrfDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabIrrfDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabIrrfDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabIrrfDb_LostFocus()
    TxtProLabIrrfDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabIrrfDb) <> 0 Then
        DescricaoProLabIrrfDb
    End If
End Sub
Private Sub DescricaoProLabIrrfDb()
    If TxtProLabIrrfDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabIrrfDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabIrrfDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabIrrfDbDescricao.Caption = ""
        If TxtProLabIrrfDb <> "" Then
            MsgBox "Débito Pro Labore Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabIrrfDb = ""
            TxtProLabIrrfDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtProLabIrrfCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabIrrfCr.SelStart = 0
    TxtProLabIrrfCr.SelLength = Len(TxtProLabIrrfCr)
    TxtProLabIrrfCr.BackColor = &H80000016
End Sub
Private Sub TxtProLabIrrfCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabIrrfCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabIrrfCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabIrrfCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabIrrfCr_LostFocus()
    TxtProLabIrrfCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabIrrfCr) <> 0 Then
        DescricaoProLabIrrfCr
    End If
End Sub
Private Sub DescricaoProLabIrrfCr()
    If TxtProLabIrrfCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabIrrfCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabIrrfCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabIrrfCrDescricao.Caption = ""
        If TxtProLabIrrfCr <> "" Then
            MsgBox " Crédito Pro Labore Irrf Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabIrrfCr = ""
            TxtProLabIrrfCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtProLabValorDb_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabValorDb.SelStart = 0
    TxtProLabValorDb.SelLength = Len(TxtProLabValorDb)
    TxtProLabValorDb.BackColor = &H80000016
End Sub
Private Sub TxtProLabValorDb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabValorDb = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabValorDb
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabValorDb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabValorDb_LostFocus()
    TxtProLabValorDb.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabValorDb) <> 0 Then
        DescricaoProLabValorDb
    End If
End Sub
Private Sub DescricaoProLabValorDb()
    If TxtProLabValorDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabValorDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabValorDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabValorDbDescricao.Caption = ""
        If TxtProLabValorDb <> "" Then
            MsgBox "Débito Pro Labore Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabValorDb = ""
            TxtProLabValorDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtProLabValorCr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProLabValorCr.SelStart = 0
    TxtProLabValorCr.SelLength = Len(TxtProLabValorCr)
    TxtProLabValorCr.BackColor = &H80000016
End Sub
Private Sub TxtProLabValorCr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProLabValorCr = ""
        FocoPoint = True
        Transfer = "Classificacao"
        Set Foco = Me.TxtProLabValorCr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProLabValorCr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("-") Then: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProLabValorCr_LostFocus()
    TxtProLabValorCr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtProLabValorCr) <> 0 Then
        DescricaoProLabValorCr
    End If
End Sub
Private Sub DescricaoProLabValorCr()
    If TxtProLabValorCr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabValorCr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabValorCrDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabValorCrDescricao.Caption = ""
        If TxtProLabValorCr <> "" Then
            MsgBox "Cédito Pro Labore Valor Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabValorCr = ""
            TxtProLabValorCr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub DescricaoProLabInssEmpDb()
    If TxtProLabInssEmpDb = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Classificacao = " + MSqlStr(TxtProLabInssEmpDb)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblProLabInssEmpDbDescricao.Caption = MNull(TblCons("Descricao"))
    Else
        LblProLabInssEmpDbDescricao.Caption = ""
        If TxtProLabInssEmpDb <> "" Then
            MsgBox "Débito Pro Labore Inss Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtProLabInssEmpDb = ""
            TxtProLabInssEmpDb.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
